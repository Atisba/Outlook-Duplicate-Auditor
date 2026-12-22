#requires -Version 5.1
<#
Classic Outlook 365: audit imported duplicate candidates, with optional quarantine.
By default never writes to the Outlook mailbox. No permanent deletion mode.
Run -Quarantine only after reviewing the report. The default move limit is 10.
#>
[CmdletBinding()]
param(
    [string]$CsvPath,
    [string]$PlanPath,
    [switch]$Quarantine,
    [string[]]$ProtectedJournalPaths,
    [ValidateRange(0,2147483647)]
    [int]$MaxMoves = 10,
    [string]$OutputDirectory = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) ('OutlookVerify-' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + [Guid]::NewGuid().ToString('N').Substring(0,6)))
)
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Нужен Windows PowerShell 5.1 (powershell.exe).' }
. (Join-Path $PSScriptRoot 'Interaction.ps1')
. (Join-Path $PSScriptRoot 'OutlookSnapshot.ps1')
. (Join-Path $PSScriptRoot 'OutlookMoveRecovery.ps1')
function Read-Snapshot($Reference) {
    $item = $null
    try { $item = $ns.GetItemFromID($Reference.EntryID,$Reference.StoreID); return Get-Snapshot $item $Reference }
    finally { Release-Com $item }
}
function Write-Row($Row, [string]$Path) {
    $Row | Export-Csv -LiteralPath $Path -Delimiter ';' -Encoding UTF8 -NoTypeInformation -Append
}
function Write-Issue([string]$Group, $Reference, [string]$Reason) {
    $issues.Add([pscustomobject]@{ Group=$Group; Folder=(Safe-Cell $Reference.Folder); EntryID=$Reference.EntryID; Reason=(Safe-Cell $Reason) })
}
function Get-QuarantineFolder([string]$StoreID) {
    if ($quarantines.ContainsKey($StoreID)) {
        $ref=$quarantines[$StoreID]
        $folder=$null
        try {
            $folder=$ns.GetFolderFromID($ref.EntryID,$StoreID)
            if ([string]$folder.EntryID -cne $ref.EntryID -or [string]$folder.StoreID -cne $StoreID -or [string]$folder.FolderPath -cne $ref.Path) {
                throw 'Quarantine folder identity changed.'
            }
            return $folder
        } catch { Release-Com $folder; throw }
    }
    $store = $null; $root = $null; $folders = $null; $destination = $null
    try {
        $store = $ns.GetStoreFromID($StoreID)
        $root = $store.GetRootFolder()
        $folders = $root.Folders
        $destination = $folders.Add($quarantineName, 6)
        $ref=[pscustomobject]@{ EntryID=[string]$destination.EntryID; Path=[string]$destination.FolderPath }
        if ([string]$destination.StoreID -cne $StoreID -or [string]::IsNullOrWhiteSpace($ref.EntryID) -or
            [string]::IsNullOrWhiteSpace($ref.Path) -or -not (Test-QuarantinePath -FolderPath $ref.Path)) {
            throw 'Не удалось подтвердить точную идентичность папки карантина.'
        }
        $quarantines.Add($StoreID,$ref)
        return $destination
    } catch { Release-Com $destination; throw }
    finally { Release-Com $folders; Release-Com $root; Release-Com $store }
}

if (Test-Path -LiteralPath $OutputDirectory) { throw 'Папка отчёта уже существует. Укажите новую папку.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
$usingPlan = -not [string]::IsNullOrWhiteSpace($PlanPath)
if ($usingPlan -and ($CsvPath -or -not $Quarantine)) { throw '-PlanPath requires -Quarantine and cannot be combined with -CsvPath.' }
if (-not $usingPlan -and -not $CsvPath) { throw 'Specify a discovery CSV or a verified plan.' }
$allRows = @(); $groups = @()
if (-not $usingPlan) {
    $report = Read-DuplicateReport -Path $CsvPath
    $allRows = $report.Rows
    $groups = $report.Groups
}
$issues = [System.Collections.Generic.List[object]]::new()
$plan = [System.Collections.Generic.List[object]]::new()
$inputLocks=[System.Collections.Generic.List[object]]::new()
$quarantines = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
$eligible = @($groups | Where-Object { $_.Group[0].Status -ceq 'SameID_MatchingFields' })
$outlook = $null; $ns = $null
$tempDir = Join-Path ([IO.Path]::GetTempPath()) ('OutlookDuplicates-' + [Guid]::NewGuid().ToString('N'))
$quarantineName = 'OutlookDuplicateAuditor-Quarantine-' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + [Guid]::NewGuid().ToString('N').Substring(0,6)

try {
    if ($usingPlan) {
        $PlanPath=(Resolve-Path -LiteralPath $PlanPath).ProviderPath
        $inputLocks.Add([IO.File]::Open($PlanPath,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
        foreach ($row in @(Read-VerifiedMovePlan -Path $PlanPath)) { $plan.Add($row) }
    }
    $previousPending=@()
    if ($Quarantine -and $ProtectedJournalPaths) {
        $protectedPaths=@($ProtectedJournalPaths | ForEach-Object { (Resolve-Path -LiteralPath $_).ProviderPath })
        foreach ($path in $protectedPaths) {
            $inputLocks.Add([IO.File]::Open($path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
        }
        $known=Get-AutomaticQuarantineInputs -JournalPaths $protectedPaths -PlanPaths @()
        if ($known.SelectionBlocked) { throw 'Известные журналы противоречивы. Перенос остановлен.' }
        $previousPending=@(foreach ($path in $known.Journals) { (Read-QuarantineJournal -Path $path -InferMissingPendingDestination).Pending })
    }
    New-Item -ItemType Directory -Path $OutputDirectory | Out-Null
    New-Item -ItemType Directory -Path $tempDir | Out-Null
    $generatedPlanPath = Join-Path $OutputDirectory 'plan.csv'
    $issuesPath = Join-Path $OutputDirectory 'skipped.csv'
    $journalPath = Join-Path $OutputDirectory 'journal.csv'
    $outlook = New-Object -ComObject Outlook.Application
    $ns = $outlook.GetNamespace('MAPI')
    if (-not $usingPlan) {
        Write-Host "CSV: $($allRows.Count) писем, $($groups.Count) групп. Проверяем $($eligible.Count) групп с совпадающими полями." -ForegroundColor Cyan
        Write-Host "Отчёты: $OutputDirectory" -ForegroundColor Cyan
        $n = 0
        foreach ($g in $eligible) {
            $n++
            Write-Progress -Activity 'Глубокая проверка писем и вложений SHA-256' -Status "$n / $($eligible.Count); подтверждено копий: $($plan.Count)" -PercentComplete ([int](100 * $n / $eligible.Count))
            # Never combine folders or stores even if the group spans several of them.
            $subgroups = @(Get-SameFolderGroups -Rows $g.Group)
            foreach ($sg in $subgroups) {
                if ($sg.Count -lt 2) { continue }
                $verified = @()
                foreach ($r in $sg.Group) {
                    try { $verified += Read-Snapshot $r }
                    catch { Write-Issue $g.Name $r $_.Exception.Message }
                }
                if ($verified.Count -ne $sg.Count) { 
                    Write-Issue $g.Name $sg.Group[0] 'Подгруппа пропущена: не все письма удалось проверить.'
                    continue
                }
                $hashGroups = @(Get-VerifiedHashGroups -Snapshots $verified)
                foreach ($hg in $hashGroups) {
                    if ($hg.Count -lt 2) {
                        Write-Issue $g.Name $hg.Group[0] 'Deep fingerprint differs from other copies.'
                    }
                }
                foreach ($entry in @(New-VerifiedMovePlan -Group $g.Name -Snapshots $verified)) { $plan.Add($entry) }
            }
        }
        Write-Progress -Activity 'Глубокая проверка писем и вложений SHA-256' -Completed
        if ($plan.Count) { $plan | Export-Csv -LiteralPath $generatedPlanPath -Delimiter ';' -NoTypeInformation -Encoding UTF8 }
        else { 'Group;Folder;StoreID;OriginalFolderID;MessageID;KeepEntryID;EntryID;Fingerprint;SizeBytes' | Set-Content -LiteralPath $generatedPlanPath -Encoding UTF8 }
        if ($issues.Count) { $issues | Export-Csv -LiteralPath $issuesPath -Delimiter ';' -NoTypeInformation -Encoding UTF8 }
        else { 'Group;Folder;EntryID;Reason' | Set-Content -LiteralPath $issuesPath -Encoding UTF8 }
        $bytes = 0L
        foreach ($p in $plan) { $bytes += [long]$p.SizeBytes }
        $summary = @(
            ('Групп в CSV: ' + $groups.Count),
            ('Проверено групп с совпадающими полями: ' + $eligible.Count),
            ('Копий в плане: ' + $plan.Count),
            ('Размер по данным Outlook, байт: ' + $bytes),
            ('Размер, ГБ (10^9 байт): ' + [Math]::Round($bytes / 1e9,3)),
            ('Записей об исключениях и несовпадениях: ' + $issues.Count),
            'Проверены текст, HTML, обычные вложения SHA-256 и основные метаданные.',
            'Не сравниваются все возможные MAPI-свойства оригинального письма.',
            'Оригинал сохраняется в каждой исходной папке; перенос между папками не анализируется как дубликат.'
        )
        $summary | Set-Content -LiteralPath (Join-Path $OutputDirectory 'summary.txt') -Encoding UTF8
        $summary | ForEach-Object { Write-Host $_ }
    } else {
        $bytes = 0L
        foreach ($p in $plan) { $bytes += [long]$p.SizeBytes }
        @(
            "Используется готовый план: $PlanPath",
            "Кандидатов в плане: $($plan.Count)",
            "Общий размер кандидатов (ГБ): $([Math]::Round($bytes / 1e9,3))",
            'Полная глубокая проверка не запускается. Перед переносом будут проверены только выбранные пары.'
        ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'summary.txt') | ForEach-Object { Write-Host $_ }
    }
    if (-not $Quarantine -or $plan.Count -eq 0) {
        Write-Host 'Режим отчёта: письма не изменены.' -ForegroundColor Green
        return
    }
    $partition=Get-CrossRunPlanPartition -Plan ($plan.ToArray()) -Pending $previousPending
    $toMove=@($partition.Allowed)
    if ($partition.Deferred.Count) {
        $partition.Deferred | Select-Object Group,StoreID,EntryID,KeepEntryID,MessageID,@{N='Reason';E={'EarlierPendingGroup'}} |
            Export-Csv -LiteralPath (Join-Path $OutputDirectory 'protected-excluded.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        Write-Warning "Отложено копий из групп незавершённых прежних операций: $($partition.Deferred.Count). Исходный полный план сохранён."
    }
    Write-Host "Доступно для переноса: $($toMove.Count) из $($plan.Count)." -ForegroundColor Cyan
    if (-not $toMove.Count) { Write-Host 'Все кандидаты защищены; почта не изменена.'; return }
    $moveCap = if ($MaxMoves -eq 0) { $toMove.Count } else { [Math]::Min($MaxMoves,$toMove.Count) }
    Write-Host "Будет перемещено не более $moveCap писем. Пропущенные записи не учитываются в лимите." -ForegroundColor Yellow
    Write-Host "Имя карантина: $quarantineName" -ForegroundColor Yellow
    if (-not (Confirm-AuditAction 'Переместить проверенные копии в карантин?')) {
        Write-Host 'Операция отменена. Письма не изменены.' -ForegroundColor Green
        return
    }
    $moved = 0; $skipped = 0; $recoveredCount = 0; $copyOnlyCount = 0; $deferredCount = 0; $resumePath = ''; $index = 0
    foreach ($p in $toMove) {
        if ($moved -ge $moveCap) { break }
        $index++
        Write-Progress -Activity 'Повторная проверка и карантин' -Status "$index / $($toMove.Count); перемещено $moved; пропущено $skipped" -PercentComplete ([int](100*$index/$toMove.Count))
        $item = $null; $keepItem = $null; $newItem = $null; $destination = $null; $newParent = $null
        try {
            # Reopen both items and compare against the audit immediately before moving.
            try {
                $item = $ns.GetItemFromID($p.EntryID,$p.StoreID)
                $keepItem = $ns.GetItemFromID($p.KeepEntryID,$p.StoreID)
                $keepRef = [pscustomobject]@{ EntryID=$p.KeepEntryID; StoreID=$p.StoreID; Folder=$p.Folder; MessageID=$p.MessageID }
                $a = Get-Snapshot $item $p
                $b = Get-Snapshot $keepItem $keepRef
                if ($a.Fingerprint -cne $p.Fingerprint -or $b.Fingerprint -cne $p.Fingerprint -or
                    $a.FolderID -cne $p.OriginalFolderID -or $b.FolderID -cne $p.OriginalFolderID -or $a.EntryID -ceq $b.EntryID) {
                    throw 'Письмо или сохраняемая копия изменились.'
                }
            } catch {
                $skipped++
                Write-Issue $p.Group $p $_.Exception.Message
                # Commit skip diagnostics immediately; a later move error must not lose them.
                Write-Row $issues[$issues.Count-1] (Join-Path $OutputDirectory 'move-skipped.csv')
                # Previously moved items may be numerous; progress shows total skips.
                continue
            }
            $destination = Get-QuarantineFolder $p.StoreID
            # Copy the validated immutable identity from the per-store map, not late COM properties.
            $destinationRef=$quarantines[$p.StoreID]
            if ([string]::IsNullOrWhiteSpace($destinationRef.EntryID) -or [string]::IsNullOrWhiteSpace($destinationRef.Path)) {
                throw 'Карантин не имеет подтверждённого ID и пути; перенос запрещён.'
            }
            $record = [ordered]@{
                Time = (Get-Date).ToString('o'); State='BeforeMove'; Group=$p.Group; StoreID=$p.StoreID
                OriginalFolder=$p.Folder; OriginalFolderID=$p.OriginalFolderID
                OldEntryID=$p.EntryID; KeepEntryID=$p.KeepEntryID; NewEntryID=''
                MessageID=$p.MessageID; Quarantine=[string]$destinationRef.Path
                QuarantineFolderID=[string]$destinationRef.EntryID
            }
            Write-Row ([pscustomobject]$record) $journalPath
            # Outlook may commit the move and then return an error. Reconcile only exact, unique evidence.
            $confirmedID=''; $copyObserved=$false
            try {
                $newItem = $item.Move($destination)
                if ($null -eq $newItem -or [string]::IsNullOrWhiteSpace([string]$newItem.EntryID)) { throw 'Outlook не вернул идентификатор перемещённого письма.' }
                $newParent=$newItem.Parent
                if ([string]$newParent.EntryID -cne $record.QuarantineFolderID -or [string]$newParent.StoreID -cne $p.StoreID -or
                    (Get-MessageID $newItem) -cne $p.MessageID) { throw 'Outlook не подтвердил точное место назначения.' }
                $confirmedID=[string]$newItem.EntryID
            } catch {
                $moveError=$_.Exception.Message
                Release-Com $newParent; $newParent=$null
                Release-Com $newItem; $newItem=$null
                Release-Com $item; $item=$null
                Release-Com $keepItem; $keepItem=$null
                Release-Com $destination; $destination=$null
                Write-Warning 'Outlook вернул ошибку переноса. Проверяется фактическое состояние письма и карантина.'
                try {
                    $currentJournal=Read-QuarantineJournal -Path $journalPath
                    if ($currentJournal.Pending.Count -ne 1) { throw 'Expected a single pending transaction.' }
                    $recovered=Resolve-QuarantineMove -Namespace $ns -Journal $currentJournal -PlanRow $p
                    if ($recovered.Status -ceq 'CopyOnly') {
                        $record.State='CopyOnly'; $record.Time=(Get-Date).ToString('o'); $record.NewEntryID=$recovered.NewEntryID
                        Write-Row ([pscustomobject]$record) $journalPath
                        $resumePath=Write-ResumePlan -Rows $toMove -ExcludedStoreID $p.StoreID -ExcludedEntryID $p.EntryID -Path (Join-Path $OutputDirectory 'resume-plan.csv')
                        $copyOnlyCount++; $copyObserved=$true
                        Write-Warning "В карантине обнаружена копия, исходное письмо остаётся доступным. Перенос остановлен. Продолжайте только по $resumePath"
                    } elseif ($recovered.Status -ceq 'Deferred') {
                        $deferred=Write-DeferredResumePlan -Rows $toMove -Journal $currentJournal -Resolution $recovered -OutputDirectory $OutputDirectory
                        $resumePath=$deferred.ResumePath
                        $deferredCount++; $copyObserved=$true
                        Write-Warning "Перенос НЕ подтверждён, журнал оставлен незавершённым. Исключено: $($deferred.ExcludedCount); осталось: $($deferred.RemainingCount). План продолжения: $resumePath"
                    } elseif ($recovered.Status -ceq 'Moved') {
                        $confirmedID=$recovered.NewEntryID
                        $recoveredCount++
                        Write-Host 'Перенос подтверждён сверкой; продолжаем.' -ForegroundColor Green
                    } else { throw 'Перенос не подтверждён; автоматическая повторная попытка запрещена.' }
                } catch {
                    throw ("Операция остановлена: $moveError. Сверка: $($_.Exception.Message). Журнал: $journalPath")
                }
            }
            if ($copyObserved) { break }
            $record.State='Moved'; $record.Time=(Get-Date).ToString('o'); $record.NewEntryID=$confirmedID
            Write-Row ([pscustomobject]$record) $journalPath
            $moved++
        } finally { Release-Com $newParent; Release-Com $newItem; Release-Com $keepItem; Release-Com $item; Release-Com $destination }
    }
    Write-Progress -Activity 'Повторная проверка и карантин' -Completed
    if ($issues.Count) { $issues | Export-Csv -LiteralPath $issuesPath -Delimiter ';' -NoTypeInformation -Encoding UTF8 }
    else { 'Group;Folder;EntryID;Reason' | Set-Content -LiteralPath $issuesPath -Encoding UTF8 }
    @("Перемещено в карантин: $moved","Пропущено при повторной проверке: $skipped","Подтверждено сверкой после ошибки: $recoveredCount","Обнаружено CopyOnly: $copyOnlyCount","Отложено незавершённых операций: $deferredCount","План продолжения (если создан): $resumePath",'Окончательного удаления нет.') |
        Tee-Object -FilePath (Join-Path $OutputDirectory 'result.txt') | ForEach-Object { Write-Host $_ }
} finally {
    Release-Com $ns; Release-Com $outlook
    foreach ($lock in $inputLocks) { $lock.Dispose() }
    if (Test-Path -LiteralPath $tempDir) { Remove-Item -LiteralPath $tempDir -Recurse -Force }
}
