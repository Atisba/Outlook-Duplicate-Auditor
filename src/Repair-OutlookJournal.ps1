#requires -Version 5.1
<#
Read-only mailbox reconciliation of a single incomplete BeforeMove transaction.
The original journal is never modified. Write a new journal only if proven.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$JournalPath,
    [Parameter(Mandatory=$true)][string]$PlanPath,
    [Parameter(Mandatory=$true)][string]$OutputDirectory
)
$ErrorActionPreference='Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Use Windows PowerShell 5.1.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
. (Join-Path $PSScriptRoot 'OutlookSnapshot.ps1')
. (Join-Path $PSScriptRoot 'OutlookMoveRecovery.ps1')
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Папка отчёта уже существует.' }
$JournalPath=(Resolve-Path -LiteralPath $JournalPath).ProviderPath
if ((Test-Path -LiteralPath ($JournalPath+'.cleanup.csv')) -or (Test-Path -LiteralPath ($JournalPath+'.finalization.csv'))) {
    throw 'После очистки или завершения старая сверка переноса недопустима. Используйте диагностику карантина (пункт 2).'
}
$PlanPath=(Resolve-Path -LiteralPath $PlanPath).ProviderPath
$journalHash=(Get-FileHash -LiteralPath $JournalPath -Algorithm SHA256).Hash
$journal=Read-QuarantineJournal -Path $JournalPath -InferMissingPendingDestination
if ($journal.Pending.Count -eq 0) { Write-Host 'В журнале нет незавершённых переносов.'; return }
$pending=$journal.Pending[0]
$plan=@(Read-VerifiedMovePlan -Path $PlanPath)
$matches=@($plan | Where-Object { $_.StoreID -ceq $pending.StoreID -and $_.EntryID -ceq $pending.OldEntryID })
if ($matches.Count -ne 1) { throw 'В выбранном плане нет единственной соответствующей записи.' }
$sourceRows=$journal.Rows
if ((Get-FileHash -LiteralPath $JournalPath -Algorithm SHA256).Hash -cne $journalHash) { throw 'Source journal changed while reading.' }
New-Item -ItemType Directory -Path $OutputDirectory | Out-Null
$tempDir=Join-Path ([IO.Path]::GetTempPath()) ('OutlookDuplicates-Recovery-' + [Guid]::NewGuid().ToString('N'))
$outlook=$null; $ns=$null
try {
    New-Item -ItemType Directory -Path $tempDir | Out-Null
    $outlook=New-Object -ComObject Outlook.Application
    $ns=$outlook.GetNamespace('MAPI')
    if ($journal.InferredPendingDestination) {
        Write-Host 'Недостающие поля назначения последней записи восстановлены в памяти из единственного согласованного карантина этого хранилища. Далее проверяются фактические данные Outlook.' -ForegroundColor Cyan
    }
    Write-Host "Подтверждённых записей: $($journal.Completed.Count). Проверяем одну незавершённую." -ForegroundColor Cyan
    Write-Host 'Сверяем идентификаторы в исходной папке и карантине; содержимое только спорного письма и оригинала.' -ForegroundColor Cyan
    $resolution=Resolve-QuarantineMove -Namespace $ns -Journal $journal -PlanRow $matches[0]
    if ((Get-FileHash -LiteralPath $JournalPath -Algorithm SHA256).Hash -cne $journalHash) { throw 'Source journal changed during reconciliation.' }
    if ($resolution.Status -ceq 'Deferred') {
        $deferred=Write-DeferredResumePlan -Rows $plan -Journal $journal -Resolution $resolution -OutputDirectory $OutputDirectory
        @(
            'Итог: Deferred — связь неучтённого письма с незавершённым переносом НЕ подтверждена.',
            "Причина: $($resolution.Reason)",
            "Исходный журнал (оставлен незавершённым): $JournalPath",
            "Исходный план: $PlanPath",
            "Известных ID карантина: $($resolution.KnownCount); фактически: $($resolution.LiveCount)",
            "Исключено записей (включая ранее учтённые): $($deferred.ExcludedCount)",
            "Осталось кандидатов на повторную проверку: $($deferred.RemainingCount)",
            "Отчёт об исключениях: $($deferred.ExcludedPath)",
            "Данные незавершённой операции: $($deferred.EvidencePath)",
            "План продолжения: $($deferred.ResumePath)",
            'Новый журнал не создан. Ничего не перемещено и не удалено. Не восстанавливайте неучтённое письмо автоматически.'
        ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'result.txt') | ForEach-Object { Write-Host $_ }
        if ($deferred.ResumePath) { Write-Host 'Для продолжения: главное меню 1 → 2. Выберите только новый resume-plan.csv; каждый кандидат будет заново проверен.' -ForegroundColor Yellow }
        else { Write-Warning 'Нет кандидатов, которые можно безопасно оставить в плане продолжения.' }
        return
    }
    $repairedPath=Join-Path $OutputDirectory 'journal.csv'
    $draftPath=Join-Path $OutputDirectory 'journal.pending.csv'
    if ($resolution.Status -cin @('Moved','CopyOnly')) {
        $last=[pscustomobject][ordered]@{
            Time=(Get-Date).ToString('o'); State=$resolution.Status; Group=$pending.Group; StoreID=$pending.StoreID
            OriginalFolder=$pending.OriginalFolder; OriginalFolderID=$pending.OriginalFolderID
            OldEntryID=$pending.OldEntryID; KeepEntryID=$pending.KeepEntryID; NewEntryID=$resolution.NewEntryID
            MessageID=$pending.MessageID; Quarantine=$pending.Quarantine; QuarantineFolderID=$pending.QuarantineFolderID
        }
        (@($sourceRows)+@($last)) | Export-Csv -LiteralPath $draftPath -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        if ($resolution.Status -ceq 'Moved') {
            $message='Спорный перенос подтверждён. Добавлена запись Moved в НОВЫЙ журнал.'
        } else {
            $message='Подтверждена дополнительная копия в карантине, но исходное письмо всё ещё доступно. Запись CopyOnly НЕ считается переносом и не будет восстановлена автоматически.'
        }
    } elseif ($resolution.Status -ceq 'NotMoved') {
        $closed=@($sourceRows | Select-Object -First ($sourceRows.Count-1))
        if ($closed.Count) { $closed | Export-Csv -LiteralPath $draftPath -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
        else { ($sourceRows[0] | ConvertTo-Csv -Delimiter ';' -NoTypeInformation | Select-Object -First 1) | Set-Content -LiteralPath $draftPath -Encoding UTF8 }
        $message='Подтверждено, что письмо осталось в исходной папке. Новый журнал содержит только завершённые операции.'
    } else { throw 'Unsupported reconciliation outcome.' }
    $validated=Read-QuarantineJournal -Path $draftPath
    if ($validated.Pending.Count) { throw 'Repaired journal validation failed.' }
    Move-Item -LiteralPath $draftPath -Destination $repairedPath
    $resumePath=''
    if ($resolution.Status -ceq 'CopyOnly') {
        $resumePath=Write-ResumePlan -Rows $plan -ExcludedStoreID $pending.StoreID -ExcludedEntryID $pending.OldEntryID -Path (Join-Path $OutputDirectory 'resume-plan.csv')
        Write-Host "Продолжайте только по плану без спорной записи: $resumePath" -ForegroundColor Yellow
    }
    @(
        $message,
        "Исходный журнал: $JournalPath",
        "План: $PlanPath",
        "Подтверждённый итог: $($resolution.Status)",
        "Поля назначения восстановлены из записей того же хранилища: $($journal.InferredPendingDestination)",
        "Карантин по журналу: $($resolution.KnownCount); фактически: $($resolution.LiveCount)",
        "Записей Moved в новом журнале: $($validated.Completed.Count)",
        "Записей CopyOnly в новом журнале: $($validated.CopyOnly.Count)",
        "План продолжения (если создан): $resumePath",
        "Новый журнал: $repairedPath",
        'Исходный журнал и почта не изменялись.'
    ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'result.txt') | ForEach-Object { Write-Host $_ }
} catch {
    @('Сверка не завершена. Автоматический откат или повторный перенос не выполнялись.', $_.Exception.Message) |
        Set-Content -LiteralPath (Join-Path $OutputDirectory 'error.txt') -Encoding UTF8
    throw
} finally {
    Release-Com $ns; Release-Com $outlook
    if (Test-Path -LiteralPath $tempDir) { Remove-Item -LiteralPath $tempDir -Recurse -Force }
}
