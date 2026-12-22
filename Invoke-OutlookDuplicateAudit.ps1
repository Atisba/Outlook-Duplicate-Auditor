#requires -Version 5.1
<#
.SYNOPSIS
    Find and verify duplicate mail in classic Outlook for Windows.
.DESCRIPTION
    With no parameters, opens the interactive console menu.
    Scan: read-only discovery with folder picker.
    Audit: deep read-only verification; optionally import a Scan CSV.
    Quarantine: load an Audit plan and re-verify each selected pair before moving.
    Restore: return journalled mail to its exact original folder.
    Manage: read-only quarantine inventory.
    Reconcile: read-only recovery of a pending journal entry using the verified plan.
    CheckQuarantine: compare selected journals against the actual quarantine IDs, without changing mail.
    VerifyQuarantine: verify selected Moved entries and their keepers against the original plan, read-only.
    No mode permanently deletes messages.
.EXAMPLE
    .\Invoke-OutlookDuplicateAudit.ps1
.EXAMPLE
    .\Invoke-OutlookDuplicateAudit.ps1 -Mode Scan
.EXAMPLE
    .\Invoke-OutlookDuplicateAudit.ps1 -Mode Audit -CsvPath 'C:\reports\duplicates.csv'
.EXAMPLE
    .\Invoke-OutlookDuplicateAudit.ps1 -Mode Quarantine -PlanPath 'C:\reports\plan.csv' -MaxMoves 10
.EXAMPLE
    .\Invoke-OutlookDuplicateAudit.ps1 -Mode Restore -JournalPath 'C:\reports\journal.csv' -MaxMoves 10
.EXAMPLE
    .\Invoke-OutlookDuplicateAudit.ps1 -Mode Manage
.EXAMPLE
    .\Invoke-OutlookDuplicateAudit.ps1 -Mode Reconcile -JournalPath 'C:\reports\journal.csv' -PlanPath 'C:\reports\plan.csv'
#>
[CmdletBinding()]
param(
    [ValidateSet('Scan','Audit','Quarantine','Restore','Manage','Reconcile','CheckQuarantine','VerifyQuarantine')]
    [string]$Mode = 'Scan',
    [string]$CsvPath,
    [string]$PlanPath,
    [string]$JournalPath,
    [string[]]$JournalPaths,
    [ValidateRange(0,2147483647)][int]$MaxChecks=10,
    [ValidateRange(0,2147483647)]
    [int]$MaxMoves = 10,
    [string]$OutputDirectory
)
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Use Windows PowerShell 5.1 (powershell.exe) with classic Outlook.' }
$interactive = $PSBoundParameters.Count -eq 0
$documents = [Environment]::GetFolderPath('MyDocuments')
Import-Module (Join-Path $PSScriptRoot 'src\AuditCore.psm1') -Force
. (Join-Path $PSScriptRoot 'src\Interaction.ps1')

function New-ReportDirectory {
    Join-Path $documents ('OutlookDuplicateAudit-' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + [Guid]::NewGuid().ToString('N').Substring(0,6))
}

function Invoke-AuditRun {
    param(
        [ValidateSet('Scan','Audit','Quarantine','Restore','Manage','Reconcile','CheckQuarantine','VerifyQuarantine')][string]$RunMode,
        [string]$ReportCsv,
        [string]$VerifiedPlan,
        [string]$RestoreJournal,
        [string[]]$AuditJournals,
        [int]$CheckLimit=10,
        [int]$MoveLimit=10,
        [string]$RunOutput
    )
    if ($AuditJournals -and $RunMode -notin @('CheckQuarantine','VerifyQuarantine')) { throw '-JournalPaths is only for CheckQuarantine/VerifyQuarantine.' }
    if ($RunMode -in @('CheckQuarantine','VerifyQuarantine') -and -not $AuditJournals) { throw 'Selected journal paths are required.' }
    if ($RunMode -eq 'VerifyQuarantine' -and -not $VerifiedPlan) { throw 'VerifyQuarantine requires the ORIGINAL verification plan.' }
    if ($ReportCsv -and $RunMode -notin @('Audit','Quarantine')) { throw '-CsvPath is only for Audit or legacy Quarantine.' }
    if ($RestoreJournal -and $RunMode -notin @('Restore','Reconcile')) { throw '-JournalPath is only for Restore or Reconcile.' }
    if ($RunMode -in @('Restore','Reconcile') -and -not $RestoreJournal) { throw 'Restore/Reconcile requires a quarantine journal.csv.' }
    if ($RunMode -eq 'Reconcile' -and -not $VerifiedPlan) { throw 'Reconcile requires the original verified plan.csv.' }
    if ($RestoreJournal) {
        if (-not (Test-Path -LiteralPath $RestoreJournal -PathType Leaf)) { throw "Quarantine journal not found: $RestoreJournal" }
        $RestoreJournal = (Resolve-Path -LiteralPath $RestoreJournal).ProviderPath
    }
    if ($VerifiedPlan -and ($RunMode -notin @('Quarantine','Reconcile','VerifyQuarantine') -or $ReportCsv)) { throw '-PlanPath is only for Quarantine, Reconcile or VerifyQuarantine, without -CsvPath.' }
    if ($RunMode -eq 'Quarantine' -and -not ($VerifiedPlan -or $ReportCsv)) { throw 'Quarantine requires an existing verification plan. Run Audit first.' }
    if ($VerifiedPlan) {
        if (-not (Test-Path -LiteralPath $VerifiedPlan -PathType Leaf)) { throw "Verification plan not found: $VerifiedPlan" }
        $VerifiedPlan = (Resolve-Path -LiteralPath $VerifiedPlan).ProviderPath
    }
    if (-not $RunOutput) { $RunOutput = New-ReportDirectory }
    if (Test-Path -LiteralPath $RunOutput) { throw "Output folder already exists: $RunOutput" }
    if ($ReportCsv) {
        if (-not (Test-Path -LiteralPath $ReportCsv -PathType Leaf)) { throw "Discovery CSV not found: $ReportCsv" }
        $ReportCsv = (Resolve-Path -LiteralPath $ReportCsv).ProviderPath
    }
    New-Item -ItemType Directory -Path $RunOutput | Out-Null
    Write-Host "Outlook Duplicate Auditor | Mode: $RunMode" -ForegroundColor Cyan
    Write-Host "Reports: $RunOutput" -ForegroundColor Cyan
    if ($RunMode -eq 'VerifyQuarantine') {
        & (Join-Path $PSScriptRoot 'src\Verify-OutlookQuarantineContent.ps1') -JournalPaths $AuditJournals -PlanPath $VerifiedPlan -MaxChecks $CheckLimit -OutputDirectory (Join-Path $RunOutput 'final-audit')
        return
    }
    if ($RunMode -eq 'CheckQuarantine') {
        & (Join-Path $PSScriptRoot 'src\Test-OutlookQuarantineJournal.ps1') -JournalPaths $AuditJournals -WaitForStable -OutputDirectory (Join-Path $RunOutput 'quarantine-audit')
        return
    }
    if ($RunMode -eq 'Reconcile') {
        & (Join-Path $PSScriptRoot 'src\Repair-OutlookJournal.ps1') -JournalPath $RestoreJournal -PlanPath $VerifiedPlan -OutputDirectory (Join-Path $RunOutput 'recovery')
        return
    }
    if ($RunMode -eq 'Restore') {
        & (Join-Path $PSScriptRoot 'src\Restore-OutlookQuarantine.ps1') -JournalPath $RestoreJournal -MaxMoves $MoveLimit -OutputDirectory (Join-Path $RunOutput 'restore')
        return
    }
    if ($RunMode -eq 'Manage') {
        & (Join-Path $PSScriptRoot 'src\Get-OutlookQuarantineInventory.ps1') -OutputDirectory (Join-Path $RunOutput 'inventory')
        return
    }
    if (-not $ReportCsv -and -not $VerifiedPlan) {
        $scanDir = Join-Path $RunOutput 'scan'
        & (Join-Path $PSScriptRoot 'src\Find-OutlookDuplicates.ps1') -OutputDirectory $scanDir
        $ReportCsv = Join-Path $scanDir 'duplicates.csv'
        if (-not (Test-Path -LiteralPath $ReportCsv)) { Write-Host 'Сканирование отменено или отчёт не создан.'; return }
    }
    if ($RunMode -eq 'Scan') { return }
    $verifyDir = if ($VerifiedPlan) { Join-Path $RunOutput 'quarantine' } else { Join-Path $RunOutput 'verification' }
    $arguments = @{ OutputDirectory=$verifyDir }
    if ($VerifiedPlan) { $arguments.PlanPath=$VerifiedPlan } else { $arguments.CsvPath=$ReportCsv }
    if ($RunMode -eq 'Quarantine') {
        $arguments.Quarantine=$true; $arguments.MaxMoves=$MoveLimit
        $arguments.ProtectedJournalPaths=@(Get-RecentQuarantineJournals -Root $documents -All | ForEach-Object { $_.FullName })
    }
    & (Join-Path $PSScriptRoot 'src\Verify-OutlookDuplicates.ps1') @arguments
}

function Select-AuditReport {
    param([ValidateSet('Discovery','Plan','OriginalPlan','Journal')][string]$Kind='Discovery')
    $fileName = if ($Kind -eq 'Plan') { 'plan.csv / resume-plan.csv' } elseif ($Kind -eq 'OriginalPlan') { 'исходный plan.csv' } elseif ($Kind -eq 'Journal') { 'journal.csv' } else { 'duplicates.csv' }
    while ($true) {
        $recent = if ($Kind -eq 'Plan') { @(Get-RecentVerificationPlans -Root $documents -Limit 5) } elseif ($Kind -eq 'OriginalPlan') { @(Get-RecentVerificationPlans -Root $documents -All | Where-Object { $_.Name -ieq 'plan.csv' } | Select-Object -First 5) } elseif ($Kind -eq 'Journal') { @(Get-RecentQuarantineJournals -Root $documents -Limit 5) } else { @(Get-RecentDiscoveryReports -Root $documents -Limit 5) }
        $recent = @($recent | Where-Object { $null -ne $_ })
        Write-Host ''
        Write-Host "Выберите отчёт ($fileName)" -ForegroundColor Cyan
        if ($recent.Count -eq 0) { Write-Host 'Автоматически найденных отчётов нет. Укажите путь вручную или вернитесь назад.' -ForegroundColor Yellow }
        for ($i=0; $i -lt $recent.Count; $i++) {
            Write-Host (" [{0}] {1} | {2}" -f ($i+1),$recent[$i].LastWriteTime.ToString('dd.MM.yyyy HH:mm:ss'),$recent[$i].FullName)
        }
        Write-Host ' [P] Указать путь к CSV вручную'
        Write-Host ' [0] Назад'
        $choice = (Read-Host 'Выбор').Trim()
        if ($choice -eq '0') { return }
        if ($choice -ieq 'P') {
            $inputPath = (Read-Host "Полный путь к $fileName").Trim()
            if ($inputPath.Length -ge 2 -and (($inputPath.StartsWith('"') -and $inputPath.EndsWith('"')) -or ($inputPath.StartsWith("'") -and $inputPath.EndsWith("'")))) {
                $inputPath = $inputPath.Substring(1,$inputPath.Length-2)
            }
            if ($inputPath -and (Test-Path -LiteralPath $inputPath -PathType Leaf) -and ([IO.Path]::GetExtension($inputPath) -ieq '.csv')) {
                if ($Kind -eq 'OriginalPlan' -and [IO.Path]::GetFileName($inputPath) -ieq 'resume-plan.csv') {
                    Write-Host 'Для финальной проверки нужен полный исходный план, а не resume-plan.csv.' -ForegroundColor Yellow
                    continue
                }
                return (Resolve-Path -LiteralPath $inputPath).ProviderPath
            }
            Write-Host 'CSV не найден. Повторите выбор.' -ForegroundColor Yellow
            continue
        }
        $number=0
        if ([int]::TryParse($choice,[ref]$number) -and $number -ge 1 -and $number -le $recent.Count) {
            return $recent[$number-1].FullName
        }
        Write-Host 'Нет такого варианта.' -ForegroundColor Yellow
    }
}

function Select-AuditJournals {
    while ($true) {
        $recent=@(Get-RecentQuarantineJournals -Root $documents -Limit 20)
        Write-Host 'Выберите журналы проверяемых карантинов (номера через запятую).' -ForegroundColor Cyan
        for ($i=0; $i -lt $recent.Count; $i++) {
            Write-Host (" [{0}] {1} | {2}" -f ($i+1),$recent[$i].LastWriteTime.ToString('dd.MM.yyyy HH:mm:ss'),$recent[$i].FullName)
        }
        Write-Host ' [P] Выбрать один журнал вручную'
        Write-Host ' [0] Назад'
        $choice=(Read-Host 'Номера (например 1,2,3)').Trim()
        if ($choice -eq '0') { return }
        if ($choice -ieq 'P') {
            $selected=Select-AuditReport -Kind Journal
            if ($selected) { return $selected }
            continue
        }
        $paths=[System.Collections.Generic.List[string]]::new()
        $seen=[System.Collections.Generic.HashSet[int]]::new()
        $valid=$true
        foreach ($part in ($choice -split ',')) {
            $n=0
            if (-not [int]::TryParse($part.Trim(),[ref]$n) -or $n -lt 1 -or $n -gt $recent.Count -or -not $seen.Add($n)) {
                $valid=$false; break
            }
            $paths.Add($recent[$n-1].FullName)
        }
        if ($valid -and $paths.Count) { return $paths.ToArray() }
        Write-Host 'Укажите неповторяющиеся номера существующих журналов.' -ForegroundColor Yellow
    }
}

function Read-MoveLimit {
    param([string]$Action='переноса')
    while ($true) {
        Write-Host "Лимит ${Action}: Enter = 10; 0 = все подходящие записи; B = назад." -ForegroundColor Yellow
        $answer = (Read-Host 'Максимум писем').Trim()
        if ($answer -ieq 'B') { return $null }
        if ($answer -eq '') { return 10 }
        $limit=0
        if ([int]::TryParse($answer,[ref]$limit) -and $limit -ge 0) { return $limit }
        Write-Host 'Введите целое неотрицательное число.' -ForegroundColor Yellow
    }
}

# The normal path never asks the user to locate the plan just generated.
function Invoke-AutomaticDiscovery {
    Write-Host 'Автоматический цикл: поиск → глубокая проверка → карантин → проверка результата → очистка по отдельному подтверждению.' -ForegroundColor Cyan
    Write-Host 'До первого подтверждения почта не изменяется. Выберите папку или корень ящика в Outlook.'
    $run=New-ReportDirectory
    Invoke-AuditRun -RunMode Audit -RunOutput $run
    $plan=Join-Path $run 'verification\plan.csv'
    if (-not (Test-Path -LiteralPath $plan -PathType Leaf)) { return }
    $entries=@(Read-VerifiedMovePlan -Path $plan)
    if (-not $entries.Count) { Write-Host 'Подтверждённых дубликатов нет.' -ForegroundColor Green; return }
    $limit=Read-MoveLimit -Action 'переноса в карантин'
    if ($null -eq $limit) { return }
    Invoke-QuarantineWithAudit -VerifiedPlan $plan -MoveLimit $limit -ExistingRun $run -ContinueCleanup
}

# Post-move audits use the actual journal and original plan of the fresh run.
function Invoke-QuarantineWithAudit {
    param([string]$VerifiedPlan,[int]$MoveLimit,[string]$ExistingRun,[switch]$ContinueCleanup)
    $run=if ($ExistingRun) { $ExistingRun } else { New-ReportDirectory }
    if (-not $ExistingRun) {
        if (Test-Path -LiteralPath $run) { throw 'Папка отчёта уже существует.' }
        New-Item -ItemType Directory -Path $run | Out-Null
    }
    Write-Host "Outlook Duplicate Auditor | Mode: Quarantine" -ForegroundColor Cyan
    Write-Host "Reports: $run" -ForegroundColor Cyan
    $failure=$null
    try {
        $existing=@(Get-RecentQuarantineJournals -Root $documents -All | ForEach-Object { $_.FullName })
        & (Join-Path $PSScriptRoot 'src\Verify-OutlookDuplicates.ps1') -PlanPath $VerifiedPlan -Quarantine -MaxMoves $MoveLimit -OutputDirectory (Join-Path $run 'quarantine') -ProtectedJournalPaths $existing
    } catch { $failure=$_ }
    $journal=Join-Path $run 'quarantine\journal.csv'
    $auditDir=Join-Path $run 'quarantine-audit'
    $auditOK=$false
    if (Test-Path -LiteralPath $journal -PathType Leaf) {
        Write-Host 'Автоматическая сверка результата переноса (только чтение)...' -ForegroundColor Cyan
        try {
            & (Join-Path $PSScriptRoot 'src\Test-OutlookQuarantineJournal.ps1') -JournalPaths @($journal) -OutputDirectory $auditDir
            $auditOK=$true
        } catch { Write-Warning "Сверка не завершена: $($_.Exception.Message). Не удаляйте карантин." }
    }
    if ($failure) { throw $failure }
    if (-not $ContinueCleanup -or -not $auditOK) { return }
    $j=Read-QuarantineJournal -Path $journal -InferMissingPendingDestination
    $reportPath=Join-Path $auditDir 'quarantine-id-audit.csv'
    if (-not (Test-Path -LiteralPath $reportPath -PathType Leaf)) { Write-Warning 'Нет отчёта сверки. Автоматическая очистка не запускается.'; return }
    $rows=@(Import-Csv -LiteralPath $reportPath -Delimiter ';' -Encoding UTF8)
    $folderCount=@($j.Completed | ForEach-Object { ([string]$_.StoreID).Length.ToString()+':'+$_.StoreID+$_.QuarantineFolderID } | Sort-Object -Unique).Count
    if ($j.Pending.Count -or $j.CopyOnly.Count -or -not (Test-FreshQuarantineAudit $rows $folderCount $j.Completed.Count (Test-Path -LiteralPath (Join-Path $auditDir 'errors.csv')))) {
        Write-Warning 'Перенос требует отдельной проверки. Автоматическая очистка не запускается; используйте пункт 2.'
        return
    }
    Write-Host 'Карантин этого запуска подтверждён. Далее можно очистить только его; другие карантины не входят в этот цикл.' -ForegroundColor Cyan
    Invoke-ScopedCleanupWorkflow -JournalPaths @($journal) -PlanPath $VerifiedPlan -Limit $MoveLimit -RunDirectory $run
}

function Invoke-QuarantineDiagnostics {
    Write-Host ''
    Write-Host 'Автоматическая проверка карантина (без изменений почты)' -ForegroundColor Cyan
    Write-Host '[1/3] Получаем количество писем и объём...'
    $run=New-ReportDirectory
    Invoke-AuditRun -RunMode Manage -RunOutput $run
    $inventory=Join-Path $run 'inventory\quarantine-inventory.csv'
    $folders=@(Import-Csv -LiteralPath $inventory -Delimiter ';' -Encoding UTF8)
    Write-Host '[2/3] Ищем журналы и исходные планы в Документах...'
    $journalFiles=@(Get-RecentQuarantineJournals -Root $documents -All | ForEach-Object { $_.FullName })
    $planFiles=@(Get-RecentVerificationPlans -Root $documents -All | Where-Object { $_.Name -ieq 'plan.csv' } | ForEach-Object { $_.FullName })
    $selection=Get-AutomaticQuarantineInputs -JournalPaths $journalFiles -PlanPaths $planFiles
    if ($selection.Issues.Count) {
        $selection.Issues | Set-Content -LiteralPath (Join-Path $run 'selection-notes.txt') -Encoding UTF8
    }
    if ($selection.SelectionBlocked) {
        foreach ($issue in $selection.Issues) { Write-Warning $issue }
        Write-Warning 'Автоматический выбор журналов небезопасен. Для ручной сверки: главное меню 4 → 4 или 5.'
        return
    }
    if (-not $selection.Journals.Count) {
        if ($folders.Count) { Write-Warning 'Есть карантины, но не найдены подходящие журналы. Укажите их вручную в служебных операциях.' }
        else { Write-Host 'Нет обнаруженных карантинов и журналов.' }
        return
    }
    Write-Host "Найдено журналов: $($selection.Journals.Count)."
    foreach ($path in $selection.Journals) { Write-Host "  $path" }
    # This is only a path-coverage hint. Exact identity is checked by the existing audit.
    foreach ($folder in $folders) {
        if (@($selection.FolderPaths | Where-Object { $_ -ceq $folder.Folder }).Count -ne 1) {
            Write-Warning "Нет однозначного соответствия пути карантина журналу: $($folder.Folder)."
        }
    }
    Write-Host '[3/3] Сверяем карантины с журналами...'
    $auditDir=Join-Path $run 'quarantine-audit'
    & (Join-Path $PSScriptRoot 'src\Test-OutlookQuarantineJournal.ps1') -JournalPaths $selection.Journals -WaitForStable -OutputDirectory $auditDir
    $reportPath=Join-Path $auditDir 'quarantine-id-audit.csv'
    if (Test-Path -LiteralPath $reportPath -PathType Leaf) {
        $rows=@(Import-Csv -LiteralPath $reportPath -Delimiter ';' -Encoding UTF8)
        $attention=@($rows | Where-Object { [long]$_.Missing -gt 0 -or [long]$_.Unjournalled -gt 0 -or [long]$_.Pending -gt 0 -or [long]$_.ExpectedCopyOnly -gt 0 -or [long]$_.ChildFolders -gt 0 -or [long]$_.CleanupResidue -gt 0 -or [long]$_.CleanupPending -gt 0 -or [long]$_.ExceptionResidue -gt 0 -or [long]$_.ExceptionPending -gt 0 -or [long]$_.FolderRemovalPending -gt 0 })
        if ($attention.Count -or (Test-Path -LiteralPath (Join-Path $auditDir 'errors.csv'))) {
            Write-Warning 'Есть расхождения или неполные данные. Оставьте карантины и журналы без изменений. Подробности в отчёте. После очистки не запускайте старую сверку незавершённого переноса по исходным журналам без отдельной проверки.'
        } else {
            Write-Host 'В проверенных папках расхождений ID не обнаружено. Это не проверка содержимого писем.' -ForegroundColor Green
        }
    } else { Write-Warning 'Нет отчёта об успешно проверенных папках. Проверка не завершена.' }
    if (-not $selection.MovedCount) { Write-Host 'Нет завершённых записей Moved для проверки содержимого.'; return }
    if ($selection.PlanMatches.Count -ne 1) {
        Write-Warning "Однозначный полный исходный план не найден (совпадений: $($selection.PlanMatches.Count)). Для проверки содержимого выберите журналы и план вручную: 4 → 5."
        return
    }
    Write-Host "Исходный план подобран автоматически: $($selection.PlanMatches[0])" -ForegroundColor Cyan
    if ((Test-Path -LiteralPath $reportPath -PathType Leaf) -and -not (Test-Path -LiteralPath (Join-Path $auditDir 'errors.csv')) -and @($rows | Where-Object { [long]$_.Unjournalled -gt 0 -or [long]$_.Pending -gt 0 }).Count) {
        Write-Host 'Автоматически проверяем содержимое только неучтённых писем и незавершённых операций (без повторной глубокой проверки учтённых пар)...' -ForegroundColor Cyan
        try {
            & (Join-Path $PSScriptRoot 'src\Verify-OutlookQuarantineContent.ps1') -JournalPaths $selection.Journals -PlanPath $selection.PlanMatches[0] -ExceptionsOnly -OutputDirectory (Join-Path $run 'exception-audit')
        } catch { Write-Warning "Проверка исключений не завершена: $($_.Exception.Message)" }
    }
    if ((Test-Path -LiteralPath $reportPath -PathType Leaf) -and -not (Test-Path -LiteralPath (Join-Path $auditDir 'errors.csv')) -and
        -not @($rows | Where-Object { [long]$_.ExpectedMoved -gt 0 }).Count) {
        Write-Host 'Учтённых Moved для глубокой проверки после очистки больше нет. Проверяйте только оставшиеся исключения. Корзина не проверялась.' -ForegroundColor Cyan
        return
    }
    Write-Host 'Для полной проверки содержимого выберите 4 → 5. Автоматическая диагностика завершена; почта не изменялась.'
}

# Chained cleanup shares a single successful-mail budget. All modifying
# phases retain explicit numeric approval; cancellation or uncertain outcome
# prevents the next stage. Always do a read-only audit afterwards.
function Invoke-ScopedCleanupWorkflow {
    param([string[]]$JournalPaths,[string]$PlanPath,[int]$Limit,[string]$RunDirectory,[string]$EquivalentReportPath)
    if (-not (Test-Path -LiteralPath $RunDirectory)) { New-Item -ItemType Directory -Path $RunDirectory | Out-Null }
    $sourceLocks=[System.Collections.Generic.List[object]]::new()
    $workflowStarted=$false
    try {
        $PlanPath=(Resolve-Path -LiteralPath $PlanPath).ProviderPath
        $JournalPaths=@($JournalPaths | ForEach-Object { (Resolve-Path -LiteralPath $_).ProviderPath })
        $seen=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $allPaths=@(foreach ($path in @($JournalPaths)+@(Get-RecentQuarantineJournals -Root $documents -All | ForEach-Object { $_.FullName })) {
            if ($seen.Add($path)) { $path }
        })
        foreach ($path in @($PlanPath)+@($allPaths)) {
            $sourceLocks.Add([IO.File]::Open($path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
        }
        $known=Get-AutomaticQuarantineInputs -JournalPaths $allPaths -PlanPaths @()
        if ($known.SelectionBlocked) { Write-Warning 'Известные журналы противоречивы. Очистка не запускается.'; return }
        $otherPaths=@($known.Journals | Where-Object { $_ -notin $JournalPaths })
        $arguments=@{
            JournalPaths=$JournalPaths; PlanPath=$PlanPath; MaxMoves=$Limit; ProtectedJournalPaths=$otherPaths
            OutputDirectory=(Join-Path $RunDirectory 'cleanup'); PassThru=$true
        }
        if ($EquivalentReportPath) { $arguments.EquivalentReportPath=$EquivalentReportPath }
        $workflowStarted=$true
        Write-Host '[1/3] Очистка учтённых копий' -ForegroundColor Cyan
        $result=@(& (Join-Path $PSScriptRoot 'src\Clear-OutlookQuarantine.ps1') @arguments)
        if ($result.Count -ne 1 -or -not (Test-AuditCleanupContinuation $result[0])) {
            Write-Host 'Очистка отменена, прервана либо результат не подтверждён. Следующий этап пропущен.' -ForegroundColor Yellow
            return
        }
        $remaining=Get-RemainingMoveLimit $Limit ([int]$result[0].Moved)
        Write-Host '[2/3] Проверка исключений и пустых папок' -ForegroundColor Cyan
        $finalArgs=@{ JournalPaths=$JournalPaths; PlanPath=$PlanPath; OutputDirectory=(Join-Path $RunDirectory 'finalization'); ProtectedJournalPaths=$otherPaths }
        if ([int]$result[0].Moved -gt 0) { $finalArgs.AfterCleanup=$true }
        if ($remaining -eq -1) { $finalArgs.FoldersOnly=$true } else { $finalArgs.MaxMoves=$remaining }
        & (Join-Path $PSScriptRoot 'src\Finalize-OutlookQuarantine.ps1') @finalArgs
    } finally {
        try {
            if ($workflowStarted) {
                Write-Host '[3/3] Итоговая сверка карантина (без изменений)' -ForegroundColor Cyan
                try {
                    & (Join-Path $PSScriptRoot 'src\Test-OutlookQuarantineJournal.ps1') -JournalPaths $JournalPaths -WaitForStable -OutputDirectory (Join-Path $RunDirectory 'post-cleanup-audit')
                } catch { Write-Warning "Итоговая сверка не завершена: $($_.Exception.Message). Сохраните все журналы." }
            }
        } finally { foreach ($lock in $sourceLocks) { $lock.Dispose() } }
        Write-Host "Отчёты цикла: $RunDirectory"
    }
}

# Prefer the existing unambiguous all-journal match. With several independent
# plans resolve each journal to one exact full plan, then ask which scope to
# process. Do not select among identical or ambiguous source plans.
function Select-CleanupInputs {
    $journalFiles=@(Get-RecentQuarantineJournals -Root $documents -All | ForEach-Object { $_.FullName })
    $planFiles=@(Get-RecentVerificationPlans -Root $documents -All | Where-Object { $_.Name -ieq 'plan.csv' } | ForEach-Object { $_.FullName })
    $selection=Get-AutomaticQuarantineInputs -JournalPaths $journalFiles -PlanPaths $planFiles
    if ($selection.SelectionBlocked) {
        foreach ($issue in $selection.Issues) { Write-Warning $issue }
        Write-Warning 'Конфликт журналов. Автоматическая очистка не запускается.'
        return
    }
    if (-not $selection.Journals.Count) { Write-Host 'Нет журналов карантина.'; return }
    if ($selection.PlanMatches.Count -eq 1) {
        return [pscustomobject]@{ Journals=$selection.Journals; PlanPath=$selection.PlanMatches[0] }
    }
    $groups=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($path in $selection.Journals) {
        $one=Get-AutomaticQuarantineInputs -JournalPaths @($path) -PlanPaths $planFiles
        if ($one.SelectionBlocked -or $one.PlanMatches.Count -ne 1) {
            Write-Warning "Не удалось однозначно связать журнал с полным планом: $path"
            Write-Warning 'Используйте ручной выбор в служебных операциях (4 → 6).'
            return
        }
        $key=$one.PlanMatches[0]
        if (-not $groups.ContainsKey($key)) { $groups.Add($key,[System.Collections.Generic.List[string]]::new()) }
        $groups[$key].Add($path)
    }
    $options=@(foreach ($key in $groups.Keys) {
        $group=Get-AutomaticQuarantineInputs -JournalPaths ($groups[$key].ToArray()) -PlanPaths @($key)
        if ($group.SelectionBlocked -or $group.PlanMatches.Count -ne 1) { throw 'Группа журналов не согласована с планом.' }
        [pscustomobject]@{ Journals=$group.Journals; PlanPath=$key }
    })
    if ($options.Count -eq 1) { return $options[0] }
    Write-Host 'Найдено несколько независимых полных планов. Выберите один цикл; остальные карантины не изменятся.' -ForegroundColor Yellow
    for ($i=0; $i -lt $options.Count; $i++) {
        Write-Host (" [{0}] {1} | журналов: {2}" -f ($i+1),$options[$i].PlanPath,$options[$i].Journals.Count)
    }
    Write-Host ' [0] Назад (Enter)'
    $choice=0
    if (-not [int]::TryParse((Read-Host 'Выбор'),[ref]$choice) -or $choice -lt 1 -or $choice -gt $options.Count) { return }
    $selected=$options[$choice-1]
    return $selected
}

function Invoke-VerifiedQuarantineCleanup {
    Write-Host 'ОЧИСТКА И ЗАВЕРШЕНИЕ КАРАНТИНА — только перенос в «Удалённые»' -ForegroundColor Cyan
    $selection=Select-CleanupInputs
    if ($null -eq $selection) { return }
    Write-Host "Полный исходный план: $($selection.PlanPath)"
    Write-Host "Журналов: $($selection.Journals.Count)"
    $selection.Journals | ForEach-Object { Write-Host "  $_" }
    $limit=Read-MoveLimit -Action 'очистки, включая исключения (общий лимит)'
    if ($null -eq $limit) { return }
    # Cached locators are hints only; all pairs are checked again live.
    $locator=@(Get-ChildItem -LiteralPath $documents -Directory -ErrorAction Stop |
        Where-Object { $_.Name -like 'OutlookDuplicateAudit-*' } |
        ForEach-Object {
            $path=Join-Path $_.FullName 'final-audit\equivalent-keepers.csv'
            if (Test-Path -LiteralPath $path -PathType Leaf) { Get-Item -LiteralPath $path }
        } | Sort-Object -Property LastWriteTimeUtc -Descending | Select-Object -First 1)
    $arguments=@{ JournalPaths=$selection.Journals; PlanPath=$selection.PlanPath; Limit=$limit; RunDirectory=(New-ReportDirectory) }
    if ($locator.Count) { $arguments.EquivalentReportPath=$locator[0].FullName }
    Invoke-ScopedCleanupWorkflow @arguments
}

function Show-DiagnosticsMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'СЛУЖЕБНЫЕ ОПЕРАЦИИ'  -ForegroundColor Cyan
        Write-Host ' [1] Только быстрый поиск дубликатов'
        Write-Host ' [2] Глубокая проверка по CSV'
        Write-Host ' [3] Сверка незавершённого переноса'
        Write-Host ' [4] Сверка ID карантинов с журналами (ручной выбор)'
        Write-Host ' [5] Финальная проверка содержимого (ручной выбор)'
        Write-Host ' [6] Очистка и завершение по выбранным журналам (с подтверждением)'
        Write-Host ' [7] Продолжить по готовому плану (без повторного поиска)'
        Write-Host ' [8] Поиск и глубокая проверка (только отчёт)'
        Write-Host ' [9] Только завершение карантина (с подтверждением)'
        Write-Host ' [0] Назад'
        $choice = (Read-Host 'Выбор').Trim()
        switch ($choice) {
            '1' { Invoke-AuditRun -RunMode Scan; return }
            '2' {
                $selected = Select-AuditReport -Kind Discovery
                if ($selected) { Invoke-AuditRun -RunMode Audit -ReportCsv $selected; return }
            }
            '3' {
                $journalSelected = Select-AuditReport -Kind Journal
                if ($journalSelected) {
                    $planSelected = Select-AuditReport -Kind Plan
                    if ($planSelected) { Invoke-AuditRun -RunMode Reconcile -RestoreJournal $journalSelected -VerifiedPlan $planSelected; return }
                }
            }
            '4' {
                $journalSelections = @(Select-AuditJournals)
                if ($journalSelections.Count) { Invoke-AuditRun -RunMode CheckQuarantine -AuditJournals $journalSelections; return }
            }
            '5' {
                $journalSelections=@(Select-AuditJournals)
                if ($journalSelections.Count) {
                    $planSelected=Select-AuditReport -Kind OriginalPlan
                    if ($planSelected) {
                        $limit=Read-MoveLimit -Action 'финальной проверки'
                        if ($null -ne $limit) { Invoke-AuditRun -RunMode VerifyQuarantine -AuditJournals $journalSelections -VerifiedPlan $planSelected -CheckLimit $limit; return }
                    }
                }
            }
            '6' {
                $journalSelections=@(Select-AuditJournals)
                if ($journalSelections.Count) {
                    $planSelected=Select-AuditReport -Kind OriginalPlan
                    if ($planSelected) {
                        $limit=Read-MoveLimit -Action 'очистки, включая исключения'
                        if ($null -ne $limit) { Invoke-ScopedCleanupWorkflow -JournalPaths $journalSelections -PlanPath $planSelected -Limit $limit -RunDirectory (New-ReportDirectory); return }
                    }
                }
            }
            '7' {
                $planSelected=Select-AuditReport -Kind Plan
                if ($planSelected) {
                    $limit=Read-MoveLimit
                    if ($null -ne $limit) { Invoke-QuarantineWithAudit -VerifiedPlan $planSelected -MoveLimit $limit -ContinueCleanup:([IO.Path]::GetFileName($planSelected) -ieq 'plan.csv'); return }
                }
            }
            '8' { Invoke-AuditRun -RunMode Audit; return }
            '9' {
                $journalSelections=@(Select-AuditJournals)
                if ($journalSelections.Count) {
                    $planSelected=Select-AuditReport -Kind OriginalPlan
                    if ($planSelected) {
                        $limit=Read-MoveLimit -Action 'обработки исключений'
                        if ($null -ne $limit) {
                            $external=@(Get-RecentQuarantineJournals -Root $documents -All | ForEach-Object { $_.FullName } | Where-Object { $_ -notin $journalSelections })
                            $known=Get-AutomaticQuarantineInputs -JournalPaths @(@($journalSelections)+$external) -PlanPaths @()
                            if ($known.SelectionBlocked) { throw 'Известные журналы противоречивы. Завершение остановлено.' }
                            & (Join-Path $PSScriptRoot 'src\Finalize-OutlookQuarantine.ps1') -JournalPaths $journalSelections -PlanPath $planSelected -MaxMoves $limit -OutputDirectory (New-ReportDirectory) -ProtectedJournalPaths $external
                            return
                        }
                    }
                }
            }
            '0' { return }
            default { Write-Host 'Нет такого варианта.' -ForegroundColor Yellow }
        }
    }
}

if (-not $interactive) {
    Invoke-AuditRun -RunMode $Mode -ReportCsv $CsvPath -VerifiedPlan $PlanPath -RestoreJournal $JournalPath -AuditJournals $JournalPaths -CheckLimit $MaxChecks -MoveLimit $MaxMoves -RunOutput $OutputDirectory
    return
}

while ($true) {
    Write-Host ''
    Write-Host '==============================================' -ForegroundColor Cyan
    Write-Host '       OUTLOOK DUPLICATE AUDITOR 0.4.2' -ForegroundColor Cyan
    Write-Host '==============================================' -ForegroundColor Cyan
    Write-Host ' [1] Автоматический цикл (поиск → карантин → очистка)'
    Write-Host ' [2] Проверить карантин (без изменений)' -ForegroundColor Green
    Write-Host ' [3] Восстановить письма (с подтверждением)' -ForegroundColor Yellow
    Write-Host ' [4] Служебные операции'
    Write-Host ' [5] Очистить и завершить карантин' -ForegroundColor Yellow
    Write-Host ' [0] Выход'
    $selection = (Read-Host 'Выберите действие').Trim()
    try {
        switch ($selection) {
            '1' { Invoke-AutomaticDiscovery }
            '2' { Invoke-QuarantineDiagnostics }
            '3' {
                $selected = Select-AuditReport -Kind Journal
                if ($selected) {
                    $limit = Read-MoveLimit -Action 'восстановления'
                    if ($null -ne $limit) { Invoke-AuditRun -RunMode Restore -RestoreJournal $selected -MoveLimit $limit }
                }
            }
            '4' { Show-DiagnosticsMenu }
            '5' { Invoke-VerifiedQuarantineCleanup }
            '0' { return }
            default { Write-Host 'Нет такого варианта.' -ForegroundColor Yellow }
        }
    } catch {
        Write-Host ("Ошибка: " + $_.Exception.Message) -ForegroundColor Red
        Write-Host 'Если ошибка возникла при перемещении, проверьте журнал и карантин перед повторным запуском.' -ForegroundColor Yellow
    }
}
