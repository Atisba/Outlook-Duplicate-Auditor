#requires -Version 5.1
<#
Classic Outlook for Microsoft 365 — read-only duplicate audit.
Select a folder or the mailbox root; quarantine and special-folder subtrees are excluded.
Nothing is deleted, moved, marked or modified in Outlook.
#>
[CmdletBinding()]
param(
    [string]$OutputDirectory = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) ('OutlookDuplicates-' + (Get-Date -Format 'yyyyMMdd-HHmmss')))
)
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw 'Запустите скрипт через Windows PowerShell 5.1 (powershell.exe), не через pwsh.'
}
function Release-Com($Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
}
function Get-SafeCell([string]$Value) {
    # Prevent Excel from interpreting text from emails as formulas.
    if ($Value -match '^[\s]*[=+@-]' -or $Value -match '^[\t\r\n]') { return "'" + $Value }
    return $Value
}
function Get-Hash([string]$Value) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [Convert]::ToBase64String($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Value))) }
    finally { $sha.Dispose() }
}
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Output folder already exists. Choose a new folder.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
. (Join-Path $PSScriptRoot 'CleanupCore.ps1')
$runID = [Guid]::NewGuid().ToString('N')
$groups = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
$seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$issues = [System.Collections.Generic.List[object]]::new()
$rows = [System.Collections.Generic.List[object]]::new()
$stats = @{ Mail = 0; NoId = 0; Folders = 0; Search = 0; Quarantine = 0; Special = 0 }
$midProperty = 'http://schemas.microsoft.com/mapi/proptag/0x1035001F'
$midAnsiProperty = 'http://schemas.microsoft.com/mapi/proptag/0x1035001E'

function Add-Issue([string]$Folder, [string]$Stage, [string]$Detail) {
    $issues.Add([pscustomobject]@{ Folder = (Get-SafeCell $Folder); Stage = $Stage; Detail = (Get-SafeCell $Detail) })
}

# The selected folder's store is resolved once. Exclude real default folder
# identities AND their paths/descendants (also for a selection inside Trash).
# Do not assume a critical default folder is absent after an Outlook error.
function New-DiscoveryScope($Namespace,[string]$StoreID) {
    $store=$null
    try {
        $store=$Namespace.GetStoreFromID($StoreID)
        if ($null -eq $store -or [string]$store.StoreID -cne $StoreID) { throw 'Хранилище выбранной папки не подтверждено.' }
        $scope=[pscustomobject]@{
            StoreID=$StoreID
            ExcludedIDs=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            ExcludedPaths=[System.Collections.Generic.List[string]]::new()
        }
        foreach ($kind in @(3,4,16,23,20)) {
            $folder=$null
            try {
                try { $folder=$store.GetDefaultFolder($kind) }
                catch { if ($kind -eq 20) { continue } else { throw "Невозможно безопасно исключить стандартную папку (тип $kind): $($_.Exception.Message)" } }
                if ($null -eq $folder) { if ($kind -eq 3) { throw 'Папка «Удалённые» не подтверждена.' } else { continue } }
                $id=[string]$folder.EntryID; $path=[string]$folder.FolderPath
                if ([string]$folder.StoreID -cne $StoreID -or -not $id -or -not $path) { throw 'Идентификатор служебной папки не подтверждён.' }
                if ($scope.ExcludedIDs.Add($id)) { $scope.ExcludedPaths.Add($path) }
            } finally { Release-Com $folder }
        }
        return $scope
    } finally { Release-Com $store }
}

function Scan-Folder($Folder) {
    $path = [string]$Folder.FolderPath
    if (Test-QuarantinePath -FolderPath $path) {
        $stats.Quarantine++
        return
    }
    if (-not (Test-CleanupKeeperFolder $path ([string]$Folder.EntryID) ([string]$Folder.StoreID) $discoveryScope)) {
        $stats.Special++
        Write-Host "Служебная папка исключена: $path" -ForegroundColor DarkGray
        return
    }
    $pa = $null
    try {
        $pa = $Folder.PropertyAccessor
        if ([int]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x36010003') -eq 2) {
            $stats.Search++
            return
        }
    } catch { } finally { Release-Com $pa }
    $stats.Folders++
    Write-Host ("Папка: " + $path) -ForegroundColor Cyan
    $items = $null
    try {
        $items = $Folder.Items
        $count = [int]$items.Count
        $store = [string]$Folder.StoreID
        for ($i = 1; $i -le $count; $i++) {
            $item = $null; $pa = $null
            try {
                $item = $items.Item($i)
                if ($null -eq $item -or [int]$item.Class -ne 43) { continue }
                $entry = [string]$item.EntryID
                if ([string]::IsNullOrWhiteSpace($entry)) {
                    Add-Issue $path 'EntryID' "Элемент $i без идентификатора"
                    continue
                }
                if (-not $seen.Add($store + '|' + $entry)) { continue }
                $stats.Mail++
                $pa = $item.PropertyAccessor
                $mid = ''
                try { $mid = ([string]$pa.GetProperty($midProperty)).Trim() }
                catch { try { $mid = ([string]$pa.GetProperty($midAnsiProperty)).Trim() } catch { } }
                if ([string]::IsNullOrWhiteSpace($mid)) {
                    $stats.NoId++
                    continue
                }
                if (-not $groups.ContainsKey($mid)) {
                    $groups.Add($mid, [System.Collections.Generic.List[object]]::new())
                }
                $groups[$mid].Add([pscustomobject]@{
                    EntryID = $entry; StoreID = $store; Folder = $path; MessageID = $mid
                })
            } catch { Add-Issue $path "Item $i" $_.Exception.Message }
            finally { Release-Com $pa; Release-Com $item }
            if (($i % 250) -eq 0) { Write-Progress -Activity 'Проверка писем' -Status "$i / $count" -PercentComplete ([int](100 * $i / $count)) }
        }
    } catch { Add-Issue $path 'Items' $_.Exception.Message }
    finally { Release-Com $items; Write-Progress -Activity 'Проверка писем' -Completed }
    $children = $null
    try {
        $children = $Folder.Folders
        for ($j = 1; $j -le [int]$children.Count; $j++) {
            $child = $null
            try { $child = $children.Item($j); Scan-Folder $child }
            catch { Add-Issue $path "Child $j" $_.Exception.Message }
            finally { Release-Com $child }
        }
    } catch { Add-Issue $path 'Folders' $_.Exception.Message }
    finally { Release-Com $children }
}

function Read-Candidate($Reference, $Namespace) {
    $item = $null; $attachments = $null
    try {
        $item = $Namespace.GetItemFromID($Reference.EntryID, $Reference.StoreID)
        $subject = [string]$item.Subject
        $sender = [string]$item.SenderEmailAddress
        $sent = ([datetime]$item.SentOn).ToString('yyyy-MM-dd HH:mm:ss')
        $received = ([datetime]$item.ReceivedTime).ToString('yyyy-MM-dd HH:mm:ss')
        $bodyHash = Get-Hash ([string]$item.Body)
        $attachments = $item.Attachments
        $parts = @()
        for ($k = 1; $k -le [int]$attachments.Count; $k++) {
            $attachment = $null
            try {
                $attachment = $attachments.Item($k)
                $parts += ([pscustomobject]@{ Name = [string]$attachment.FileName; Size = [long]$attachment.Size })
            } finally { Release-Com $attachment }
        }
        $signature = [ordered]@{
            Subject = $subject; Sender = $sender; Sent = $sent
            BodyHash = $bodyHash; Attachments = $parts
            To = [string]$item.To; CC = [string]$item.CC
        } | ConvertTo-Json -Compress -Depth 5
        return [pscustomobject]@{
            Reference = $Reference; Subject = $subject; Sender = $sender; Sent = $sent; Received = $received
            Bytes = [long]$item.Size; AttachmentCount = [int]$attachments.Count; Check = (Get-Hash $signature)
        }
    } catch {
        Add-Issue $Reference.Folder 'Compare' $_.Exception.Message
        return [pscustomobject]@{ Reference = $Reference; Subject = ''; Sender = ''; Sent = ''; Received = ''; Bytes = $null; AttachmentCount = $null; Check = $null }
    } finally { Release-Com $attachments; Release-Com $item }
}

$outlook = $null; $ns = $null; $selected = $null
try {
    try { $outlook = New-Object -ComObject Outlook.Application }
    catch { throw 'Не удалось подключиться к классическому Outlook. Откройте Outlook (classic) с настроенным профилем и повторите запуск.' }
    $ns = $outlook.GetNamespace('MAPI')
    Write-Host 'Выберите папку или корень почтового ящика в открывшемся окне Outlook.' -ForegroundColor Yellow
    $selected = $ns.PickFolder()
    if ($null -eq $selected) { Write-Host 'Выбор отменён.'; return }
    $discoveryScope=New-DiscoveryScope $ns ([string]$selected.StoreID)
    Write-Host 'Корзина, спам, черновики, исходящие и служебные папки исключаются вместе с их дочерними папками.' -ForegroundColor Cyan
    Scan-Folder $selected
    Write-Host 'Сопоставление найденных копий...' -ForegroundColor Cyan
    $groupNo = 0; $extra = 0; $matchedExtra = 0
    foreach ($pair in $groups.GetEnumerator()) {
        if ($pair.Value.Count -lt 2) { continue }
        $groupNo++
        $extra += $pair.Value.Count - 1
        $members = @(foreach ($ref in $pair.Value) { Read-Candidate $ref $ns })
        $hashes = @($members | Where-Object { $_.Check } | Select-Object -ExpandProperty Check -Unique)
        $allRead = @($members | Where-Object { $_.Check }).Count -eq $members.Count
        $status = if ($allRead -and $hashes.Count -eq 1) { 'SameID_MatchingFields' } elseif (-not $allRead) { 'SameID_IncompleteCheck' } else { 'SameID_DifferentFields' }
        if ($status -eq 'SameID_MatchingFields') { $matchedExtra += $members.Count - 1 }
        $scope = if (@($members | ForEach-Object { $_.Reference.Folder } | Select-Object -Unique).Count -gt 1) { 'AcrossFolders' } else { 'SameFolder' }
        foreach ($m in $members) {
            $rows.Add([pscustomobject][ordered]@{
                RunID = $runID; Group = $groupNo; Copies = $members.Count; Status = $status; Scope = $scope
                Folder = (Get-SafeCell $m.Reference.Folder); Subject = (Get-SafeCell $m.Subject); Sender = (Get-SafeCell $m.Sender)
                Sent = $m.Sent; Received = $m.Received; SizeBytes = $m.Bytes; AttachmentCount = $m.AttachmentCount
                MessageID = (Get-SafeCell $m.Reference.MessageID); EntryID = $m.Reference.EntryID; StoreID = $m.Reference.StoreID
            })
        }
    }
    New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    $reportPath = Join-Path $OutputDirectory 'duplicates.csv'
    $errorsPath = Join-Path $OutputDirectory 'errors.csv'
    if ($rows.Count) { $rows | Export-Csv -LiteralPath $reportPath -NoTypeInformation -Encoding UTF8 -Delimiter ';' }
    else { 'RunID;Group;Copies;Status;Scope;Folder;Subject;Sender;Sent;Received;SizeBytes;AttachmentCount;MessageID;EntryID;StoreID' | Set-Content -LiteralPath $reportPath -Encoding UTF8 }
    if ($issues.Count) { $issues | Export-Csv -LiteralPath $errorsPath -NoTypeInformation -Encoding UTF8 -Delimiter ';' }
    else { 'Folder;Stage;Detail' | Set-Content -LiteralPath $errorsPath -Encoding UTF8 }
    $summary = @(
        ('RunID: ' + $runID),
        ('Проверено папок: ' + $stats.Folders),
        ('Проверено писем: ' + $stats.Mail),
        ('Писем без доступного Message-ID: ' + $stats.NoId),
        ('Пропущено поисковых папок: ' + $stats.Search),
        ('Пропущено папок карантина: ' + $stats.Quarantine),
        ('Пропущено служебных папок (включая исключённые поддеревья): ' + $stats.Special),
        ('Групп с одинаковым Message-ID: ' + $groupNo),
        ('Потенциально лишних копий по Message-ID: ' + $extra),
        ('Копий в группах с совпадающими проверенными полями: ' + $matchedExtra),
        ('Ошибок чтения: ' + $issues.Count),
        '',
        'Ничего не удалено и не перемещено.',
        'Совпадение ID и полей не доказывает побайтовое равенство вложений/HTML.',
        'Копии в разных папках могут быть намеренными.',
        'Вывод охватывает только доступные Outlook письма; неполная синхронизация может ограничить результаты.'
    )
    $summary | Set-Content -LiteralPath (Join-Path $OutputDirectory 'summary.txt') -Encoding UTF8
    $summary | ForEach-Object { Write-Host $_ }
    Write-Host ("Отчёты: " + $OutputDirectory) -ForegroundColor Green
} finally {
    Release-Com $selected; Release-Com $ns; Release-Com $outlook
}
