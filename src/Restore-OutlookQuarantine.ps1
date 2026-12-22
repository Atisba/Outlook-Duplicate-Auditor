#requires -Version 5.1
<#
Restore only positively journalled items, by exact Outlook identity.
Uncertain moves and changed/missing folders are never guessed or recreated.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$JournalPath,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [ValidateRange(0,2147483647)][int]$MaxMoves=10
)
$ErrorActionPreference='Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Use Windows PowerShell 5.1.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
. (Join-Path $PSScriptRoot 'Interaction.ps1')
. (Join-Path $PSScriptRoot 'CleanupCore.ps1')
. (Join-Path $PSScriptRoot 'FinalizationCore.ps1')
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Папка отчёта уже существует.' }
$JournalPath=(Resolve-Path -LiteralPath $JournalPath).ProviderPath
$report=Read-QuarantineJournal -Path $JournalPath -InferMissingPendingDestination
$cleanup=Read-CleanupAuditState $JournalPath @($report.Completed)
$finalization=Read-FinalizationState $JournalPath $report
if ($cleanup.Ledger.Pending -or $null -ne $finalization.Pending) { throw 'Есть незавершённая операция очистки/завершения. Восстановление запрещено до проверки.' }
$records=@($report.Completed | Where-Object { (Get-CleanupAuditStatus $cleanup $_) -ceq 'Outstanding' -and (Get-FinalizationFolderStatus $finalization $_) -ceq 'Active' })
Write-Host "Исключено уже обработанных или завершённых записей: $($report.Completed.Count-$records.Count)."
$pending=$report.Pending
$copyOnly=$report.CopyOnly
$cap=if ($MaxMoves -eq 0) { $records.Count } else { [Math]::Min($MaxMoves,$records.Count) }
Write-Host "Журнал переноса: $JournalPath"
Write-Host "Подтверждённых записей: $($records.Count); незавершённых: $($pending.Count)." -ForegroundColor Cyan
if ($copyOnly.Count) { Write-Warning "Записей CopyOnly: $($copyOnly.Count). Они не считаются переносом и не восстанавливаются автоматически." }
if ($pending.Count) { Write-Warning 'Незавершённая запись BeforeMove не будет восстановлена автоматически. Проверьте её вручную.' }
if ($cap -eq 0) { Write-Host 'Нет подтверждённых перемещений для восстановления.'; return }
Write-Host "Будет возвращено не более $cap писем. Исходные папки не создаются и не переименовываются." -ForegroundColor Yellow
if (-not (Confirm-AuditAction 'Вернуть указанные письма из карантина в исходные папки?')) { Write-Host 'Отменено. Письма не изменены.'; return }

function Release-Com($Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
}
function Get-MessageID($Item) {
    $pa=$null
    try {
        $pa=$Item.PropertyAccessor
        try { return ([string]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001F')).Trim() }
        catch { return ([string]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001E')).Trim() }
    } finally { Release-Com $pa }
}
function Write-Row($Row,[string]$Path) {
    $Row | Export-Csv -LiteralPath $Path -Delimiter ';' -Encoding UTF8 -NoTypeInformation -Append
}
function Safe-Cell([string]$Value) {
    if ($Value -match '^\s*[=+@-]' -or $Value -match '^[\t\r\n]') { return "'"+$Value }
    return $Value
}
New-Item -ItemType Directory -Path $OutputDirectory | Out-Null
$restoreLog=Join-Path $OutputDirectory 'restore-journal.csv'
$skippedLog=Join-Path $OutputDirectory 'skipped.csv'
$outlook=$null; $ns=$null; $restored=0; $skipped=0; $index=0
try {
    $outlook=New-Object -ComObject Outlook.Application
    $ns=$outlook.GetNamespace('MAPI')
    foreach ($r in $records) {
        if (-not (Test-CleanupAuditStateUnchanged $cleanup) -or -not (Test-FinalizationUnchanged $finalization)) { throw 'Журналы очистки изменились. Восстановление остановлено.' }
        if ($restored -ge $cap) { break }
        $index++
        Write-Progress -Activity 'Восстановление из карантина' -Status "$index / $($records.Count); возвращено $restored" -PercentComplete ([int](100*$index/$records.Count))
        $item=$null; $currentFolder=$null; $originalFolder=$null; $restoredItem=$null; $restoredParent=$null
        try {
            try {
                $item=$ns.GetItemFromID($r.NewEntryID,$r.StoreID)
                if ($null -eq $item -or [int]$item.Class -ne 43 -or [string]$item.EntryID -cne $r.NewEntryID) { throw 'Письмо не найдено по точному EntryID.' }
                $currentFolder=$item.Parent
                if ([string]$currentFolder.EntryID -cne $r.QuarantineFolderID -or [string]$currentFolder.StoreID -cne $r.StoreID -or
                    [string]$currentFolder.FolderPath -cne $r.Quarantine -or -not (Test-QuarantinePath -FolderPath ([string]$currentFolder.FolderPath))) {
                    throw 'Письмо уже не находится в указанном карантине.'
                }
                if ((Get-MessageID $item) -cne $r.MessageID) { throw 'Message-ID изменился.' }
                $originalFolder=$ns.GetFolderFromID($r.OriginalFolderID,$r.StoreID)
                if ($null -eq $originalFolder -or [string]$originalFolder.EntryID -cne $r.OriginalFolderID -or
                    [string]$originalFolder.StoreID -cne $r.StoreID -or [string]$originalFolder.FolderPath -cne $r.OriginalFolder -or
                    (Test-QuarantinePath -FolderPath ([string]$originalFolder.FolderPath))) {
                    throw 'Исходная папка удалена, переименована или изменилась.'
                }
            } catch {
                $skipped++
                Write-Row ([pscustomobject][ordered]@{
                    Time=(Get-Date).ToString('o'); Group=$r.Group; StoreID=$r.StoreID; QuarantineEntryID=$r.NewEntryID
                    OriginalFolder=(Safe-Cell $r.OriginalFolder); Reason=(Safe-Cell $_.Exception.Message)
                }) $skippedLog
                Write-Warning "Группа $($r.Group): запись пропущена; письмо не перемещено."
                continue
            }
            $log=[ordered]@{
                Time=(Get-Date).ToString('o'); State='BeforeRestore'; Group=$r.Group; StoreID=$r.StoreID
                OriginalFolder=$r.OriginalFolder; OriginalFolderID=$r.OriginalFolderID; Quarantine=$r.Quarantine
                QuarantineFolderID=$r.QuarantineFolderID; QuarantineEntryID=$r.NewEntryID; OriginalEntryIDBeforeMove=$r.OldEntryID
                RestoredEntryID=''; MessageID=$r.MessageID; SourceJournal=$JournalPath
            }
            Write-Row ([pscustomobject]$log) $restoreLog
            try {
                $restoredItem=$item.Move($originalFolder)
                if ($null -eq $restoredItem -or [string]::IsNullOrWhiteSpace([string]$restoredItem.EntryID)) { throw 'Outlook не вернул идентификатор восстановленного письма.' }
                $restoredParent=$restoredItem.Parent
                if ([string]$restoredParent.EntryID -cne $r.OriginalFolderID -or [string]$restoredParent.StoreID -cne $r.StoreID -or
                    (Get-MessageID $restoredItem) -cne $r.MessageID) {
                    throw 'Не удалось подтвердить результат восстановления.'
                }
                $log.State='Restored'; $log.Time=(Get-Date).ToString('o'); $log.RestoredEntryID=[string]$restoredItem.EntryID
                Write-Row ([pscustomobject]$log) $restoreLog
            } catch {
                throw ("Восстановление остановлено. Состояние последней операции требует проверки по журналу: $restoreLog. " + $_.Exception.Message)
            }
            $restored++
        } finally {
            Release-Com $restoredParent; Release-Com $restoredItem; Release-Com $originalFolder; Release-Com $currentFolder; Release-Com $item
        }
    }
    Write-Progress -Activity 'Восстановление из карантина' -Completed
    if (-not (Test-Path -LiteralPath $skippedLog)) { 'Time;Group;StoreID;QuarantineEntryID;OriginalFolder;Reason' | Set-Content -LiteralPath $skippedLog -Encoding UTF8 }
    @(
        "Восстановлено писем: $restored",
        "Пропущено: $skipped",
        "Незавершённых записей исходного журнала: $($pending.Count)",
        "Отчёты: $OutputDirectory",
        'Карантин и исходный журнал сохранены. Окончательного удаления нет.'
    ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'result.txt') | ForEach-Object { Write-Host $_ }
} finally { Release-Com $ns; Release-Com $outlook }
