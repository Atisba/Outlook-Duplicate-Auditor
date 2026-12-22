#requires -Version 5.1
<#
Read-only inventory of utility-created quarantine folders at mailbox store roots.
#>
[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$OutputDirectory)
$ErrorActionPreference='Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Use Windows PowerShell 5.1.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Папка отчёта уже существует.' }
New-Item -ItemType Directory -Path $OutputDirectory | Out-Null
function Release-Com($Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
}
function Safe-Cell([string]$Value) {
    if ($Value -match '^\s*[=+@-]' -or $Value -match '^[\t\r\n]') { return "'"+$Value }
    return $Value
}
$rows=[System.Collections.Generic.List[object]]::new()
$issues=[System.Collections.Generic.List[object]]::new()
function Add-Issue([string]$Path,[string]$Reason) {
    $issues.Add([pscustomobject]@{ Folder=(Safe-Cell $Path); Reason=(Safe-Cell $Reason) })
}
function Measure-QuarantineFolder($Folder,$Stats) {
    $items=$null; $children=$null; $path='Unknown folder'
    try {
        $path=[string]$Folder.FolderPath
        $Stats.Folders++
        try {
            $items=$Folder.Items
            $count=[int]$items.Count
            for ($i=1; $i -le $count; $i++) {
                $item=$null
                try {
                    $item=$items.Item($i)
                    if ($null -eq $item) { throw 'Outlook returned no item.' }
                    if ([int]$item.Class -eq 43) {
                        $Stats.Mail++
                        $Stats.Bytes += [long]$item.Size
                    } else { $Stats.Other++ }
                } catch { $Stats.Errors++; Add-Issue $path "Item ${i}: $($_.Exception.Message)" }
                finally { Release-Com $item }
            }
        } catch { $Stats.Errors++; Add-Issue $path $_.Exception.Message }
        try {
            $children=$Folder.Folders
            for ($j=1; $j -le [int]$children.Count; $j++) {
                $child=$null
                try { $child=$children.Item($j); Measure-QuarantineFolder $child $Stats }
                catch { $Stats.Errors++; Add-Issue $path $_.Exception.Message }
                finally { Release-Com $child }
            }
        } catch { $Stats.Errors++; Add-Issue $path $_.Exception.Message }
    } finally { Release-Com $children; Release-Com $items }
}
$outlook=$null; $ns=$null; $stores=$null
try {
    $outlook=New-Object -ComObject Outlook.Application
    $ns=$outlook.GetNamespace('MAPI')
    $stores=$ns.Stores
    for ($si=1; $si -le [int]$stores.Count; $si++) {
        $store=$null; $root=$null; $folders=$null; $storeName="Store $si"
        try {
            $store=$stores.Item($si)
            $storeName=[string]$store.DisplayName
            $root=$store.GetRootFolder()
            $folders=$root.Folders
            for ($fi=1; $fi -le [int]$folders.Count; $fi++) {
                $folder=$null
                try {
                    $folder=$folders.Item($fi)
                    if (-not (Test-QuarantinePath -FolderPath ([string]$folder.FolderPath))) { continue }
                    $stats=@{ Folders=0; Mail=0; Other=0; Bytes=0L; Errors=0 }
                    Write-Host "Карантин: $($folder.FolderPath)" -ForegroundColor Cyan
                    Measure-QuarantineFolder $folder $stats
                    $rows.Add([pscustomobject][ordered]@{
                        Store=(Safe-Cell $storeName); Folder=(Safe-Cell ([string]$folder.FolderPath))
                        CreatedFromName=(Get-QuarantineTimestamp -Name ([string]$folder.Name))
                        MailCount=$stats.Mail; OtherItems=$stats.Other; SizeBytes=$stats.Bytes; SizeGB=[Math]::Round($stats.Bytes/1e9,3)
                        Folders=$stats.Folders; ReadErrors=$stats.Errors
                    })
                } catch { Add-Issue $storeName $_.Exception.Message }
                finally { Release-Com $folder }
            }
        } catch { Add-Issue $storeName $_.Exception.Message }
        finally { Release-Com $folders; Release-Com $root; Release-Com $store }
    }
    $reportPath=Join-Path $OutputDirectory 'quarantine-inventory.csv'
    $issuesPath=Join-Path $OutputDirectory 'errors.csv'
    if ($rows.Count) {
        $rows | Export-Csv -LiteralPath $reportPath -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        $rows | Format-Table Folder,CreatedFromName,MailCount,SizeGB,ReadErrors -AutoSize -Wrap | Out-Host
    } else { 'Store;Folder;CreatedFromName;MailCount;OtherItems;SizeBytes;SizeGB;Folders;ReadErrors' | Set-Content -LiteralPath $reportPath -Encoding UTF8 }
    if ($issues.Count) { $issues | Export-Csv -LiteralPath $issuesPath -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
    else { 'Folder;Reason' | Set-Content -LiteralPath $issuesPath -Encoding UTF8 }
    $mail=0L; $bytes=0L
    foreach ($row in $rows) { $mail += [long]$row.MailCount; $bytes += [long]$row.SizeBytes }
    @(
        "Найдено папок карантина в корнях хранилищ: $($rows.Count)",
        "Писем: $mail",
        "Размер по данным Outlook (ГБ): $([Math]::Round($bytes/1e9,3))",
        "Ошибок чтения: $($issues.Count)",
        'При ошибках результаты могут быть неполными. Дата извлечена из имени карантина.',
        'Письма и папки не изменены.',
        "Отчёты: $OutputDirectory"
    ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'summary.txt') | ForEach-Object { Write-Host $_ }
} finally { Release-Com $stores; Release-Com $ns; Release-Com $outlook }
