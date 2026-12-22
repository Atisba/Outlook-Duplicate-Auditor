# Shared reconciliation functions. They do not change Outlook or write journals.
function Get-ExactFolder($Namespace,[string]$EntryID,[string]$StoreID,[string]$Path) {
    $folder=$null
    try {
        $folder=$Namespace.GetFolderFromID($EntryID,$StoreID)
        if ($null -eq $folder -or [string]$folder.EntryID -cne $EntryID -or [string]$folder.StoreID -cne $StoreID -or
            [string]$folder.FolderPath -cne $Path) { throw 'Folder identity or path differs from journal.' }
        return $folder
    } catch { Release-Com $folder; throw }
}
# Validate the complete single-column SAFEARRAY, independent of dimension order.
function Convert-EntryIDTableArray($Data,[int]$ExpectedCount) {
    if ($ExpectedCount -lt 1 -or $Data -isnot [System.Array] -or $Data.Rank -ne 2 -or
        ($Data.GetLength(0) -ne 1 -and $Data.GetLength(1) -ne 1) -or $Data.Length -ne $ExpectedCount) {
        throw 'Unexpected EntryID table array shape or row count.'
    }
    $ids=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($value in $Data) {
        if ($value -isnot [string] -or [string]::IsNullOrWhiteSpace($value) -or -not $ids.Add($value)) {
            throw 'Invalid or duplicate EntryID in folder table.'
        }
    }
    foreach ($id in $ids) { $id }
}
# Resolve table IDs not already known as permanent journal IDs.
# The resolver opens only unmatched rows; it must prove the exact parent folder.
function Get-CanonicalTableIDs {
    param([string[]]$RawIDs,[string[]]$KnownIDs,[scriptblock]$ResolveID)
    $known=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in $KnownIDs) { if (-not $known.Add($id)) { throw 'Duplicate known quarantine ID.' } }
    $unmatched=@($RawIDs | Where-Object { -not $known.Contains($_) })
    Write-Host "Карантин: $($RawIDs.Count-$unmatched.Count) ID совпали с журналом; требуется разрешить $($unmatched.Count) ID через Outlook." -ForegroundColor Cyan
    $seen=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $resolved=0
    foreach ($raw in $RawIDs) {
        $id=$raw
        if (-not $known.Contains($raw)) {
            $resolved++
            if ($resolved -eq 1 -or $resolved % 25 -eq 0 -or $resolved -eq $unmatched.Count) {
                Write-Host "Карантин: разрешение ID $resolved / $($unmatched.Count)..." -ForegroundColor Cyan
            }
            $id=& $ResolveID $raw
        }
        if ($id -isnot [string] -or [string]::IsNullOrWhiteSpace($id) -or -not $seen.Add($id)) {
            throw 'Invalid or duplicate permanent quarantine ID; reconciliation stopped.'
        }
    }
    foreach ($id in $seen) { $id }
}
# Used only if the moving item is not positively found in the source by direct lookup.
# Compare every table row with the probe using the provider, never infer absence from string inequality.
function Get-TableProbeMatches {
    param([string[]]$RawIDs,[string[]]$ProbeIDs,[scriptblock]$CompareID)
    foreach ($probe in $ProbeIDs) {
        $hits=0; $n=0
        foreach ($raw in $RawIDs) {
            $n++
            if ($n % 250 -eq 0) { Write-Host "Исходная папка: сравнение ID $n / $($RawIDs.Count)..." -ForegroundColor Cyan }
            $same=($raw -ieq $probe)
            if (-not $same) {
                $same=& $CompareID $raw $probe
                if ($same -isnot [bool]) { throw 'Provider did not return a Boolean identity comparison.' }
            }
            if ($same) { $hits++ }
            if ($hits -gt 1) { throw 'Multiple table rows refer to the same probe ID.' }
        }
        if ($hits -eq 1) { $probe }
    }
}
function Get-CanonicalFolderItemID($Namespace,[string]$StoreID,[string]$FolderID,[string]$FolderPath,[string]$TableID,$KnownPermanentIDs,$CandidateCapture) {
    $item=$null; $parent=$null
    try {
        # Called before releasing the table: short-term IDs may be session/table scoped.
        $item=$Namespace.GetItemFromID($TableID,$StoreID)
        if ($null -eq $item) { throw 'Unable to open table identity.' }
        $parent=$item.Parent
        if ([string]$parent.EntryID -cne $FolderID -or [string]$parent.StoreID -cne $StoreID -or
            [string]$parent.FolderPath -cne $FolderPath) { throw 'Table item is not in the expected folder.' }
        $id=[string]$item.EntryID
        if ([string]::IsNullOrWhiteSpace($id)) { throw 'Empty permanent quarantine ID.' }
        if ($null -ne $CandidateCapture -and -not $KnownPermanentIDs.Contains($id)) {
            if ($null -ne $CandidateCapture.Item -or -not [string]::IsNullOrWhiteSpace($CandidateCapture.EntryID)) {
                throw 'Multiple unresolved quarantine rows; manual review required.'
            }
            # The table lookup has already succeeded. Retain this one reference, never reopen its permanent ID.
            $CandidateCapture.EntryID=$id
            $CandidateCapture.Item=$item
            $item=$null # ownership transferred to Get-FolderEntryIDs
            Write-Host 'Найдено неучтённое письмо. Сохраняем уже открытый объект до окончания сверки таблицы.' -ForegroundColor Cyan
        }
        return $id
    } finally { Release-Com $parent; Release-Com $item }
}
function Get-FolderEntryIDs {
    param($Folder,[string]$Label,$Namespace,[string[]]$KnownEntryIDs=@(),[string[]]$ProbeEntryIDs=@(),[switch]$ResolveUnmatched,$CandidateCapture,[switch]$InventoryOnly)
    $items=$null; $table=$null; $columns=$null; $column=$null
    $clock=[Diagnostics.Stopwatch]::StartNew()
    try {
        Write-Host "${Label}: читаем количество элементов Outlook..." -ForegroundColor Cyan
        $items=$Folder.Items
        $count=[int]$items.Count
        Write-Host "${Label}: $count элементов. Получаем таблицу EntryID без открытия писем..." -ForegroundColor Cyan
        $table=$Folder.GetTable('',0) # olUserItems; no filter
        $columns=$table.Columns
        [void]$columns.RemoveAll()
        $column=$columns.Add('EntryID')
        if ([int]$columns.Count -ne 1 -or [int]$table.GetRowCount() -ne $count) {
            throw 'EntryID table and folder item counts disagree. Reconciliation stopped.'
        }
        $rawIDs=@()
        if ($count -gt 0) {
            Write-Host "${Label}: получаем $count идентификаторов одним запросом..." -ForegroundColor Cyan
            $data=$table.GetArray($count)
            $rawIDs=@(Convert-EntryIDTableArray $data $count)
        }
        Write-Host "${Label}: получено $($rawIDs.Count) уникальных табличных ID." -ForegroundColor Green
        $ids=$rawIDs
        if ($ResolveUnmatched) {
            if ($InventoryOnly -and $null -ne $CandidateCapture) { throw 'Inventory-only cannot capture a candidate.' }
            if (-not $InventoryOnly -and ($null -eq $CandidateCapture -or $null -ne $CandidateCapture.Item -or $null -ne $CandidateCapture.Snapshot -or
                -not [string]::IsNullOrWhiteSpace($CandidateCapture.EntryID))) { throw 'Invalid candidate capture state.' }
            $folderStoreID=[string]$Folder.StoreID; $folderID=[string]$Folder.EntryID; $folderPath=[string]$Folder.FolderPath
            $knownPermanentIDs=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($id in $KnownEntryIDs) { if (-not $knownPermanentIDs.Add($id)) { throw 'Duplicate known quarantine ID.' } }
            $ids=@(Get-CanonicalTableIDs -RawIDs $rawIDs -KnownIDs $KnownEntryIDs -ResolveID {
                param($raw)
                Get-CanonicalFolderItemID $Namespace $folderStoreID $folderID $folderPath $raw $knownPermanentIDs $CandidateCapture
            })
            if ($ids.Count -ne $count) { throw 'Permanent ID count disagrees with table count.' }
            if (-not $InventoryOnly) {
            # Prove full journal coverage and the exact extra row before reading the extra item's content.
            $livePermanentIDs=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($id in $ids) { if (-not $livePermanentIDs.Add($id)) { throw 'Duplicate permanent quarantine ID.' } }
            if (-not $knownPermanentIDs.IsSubsetOf($livePermanentIDs)) { throw 'Quarantine is missing previously journalled items; manual review required.' }
            $unknown=@($ids | Where-Object { -not $knownPermanentIDs.Contains($_) })
            if ($unknown.Count -gt 1) { throw 'Multiple unjournalled quarantine IDs.' }
            if ($unknown.Count -eq 1) {
                if ($null -eq $CandidateCapture.Item -or $CandidateCapture.EntryID -cne $unknown[0]) { throw 'Unique unjournalled item was not captured.' }
                if ([int]$table.GetRowCount() -ne $count -or [int]$items.Count -ne $count) { throw 'Quarantine count changed before fingerprint check.' }
                # Read the actual Message-ID before fingerprinting. A mismatch is NOT move evidence.
                $ref=[pscustomobject]@{ EntryID=$CandidateCapture.EntryID; StoreID=$folderStoreID; Folder=$folderPath; MessageID=$CandidateCapture.MessageID }
                $parent=$null
                try {
                    $parent=$CandidateCapture.Item.Parent
                    if ([string]$CandidateCapture.Item.EntryID -cne $unknown[0] -or
                        [string]$parent.EntryID -cne $folderID -or [string]$parent.StoreID -cne $folderStoreID -or
                        [string]$parent.FolderPath -cne $folderPath) { throw 'Captured quarantine item identity changed.' }
                    try { $CandidateCapture.ObservedMessageID=[string](Get-MessageID $CandidateCapture.Item) }
                    catch { $CandidateCapture.ObservedMessageID='' }
                } finally { Release-Com $parent }
                if ([string]::IsNullOrWhiteSpace($CandidateCapture.ObservedMessageID)) {
                    $CandidateCapture.DeferredReason='MessageIDUnavailable'
                    Write-Warning 'Message-ID неучтённого письма недоступен. Перенос не подтверждён; все кандидаты этого хранилища будут отложены.'
                } elseif ($CandidateCapture.ObservedMessageID -cne $CandidateCapture.MessageID) {
                    $CandidateCapture.DeferredReason='MessageIDMismatch'
                    Write-Warning 'Message-ID неучтённого письма отличается от плана. Это не доказательство переноса или копирования. Подготовим отдельный план без связанных записей.'
                } else {
                    # Snapshot the retained object while the table is STILL open. No second GetItemFromID.
                    Write-Host 'Карантин: проверяем содержимое уже открытого неучтённого письма (без повторного открытия)...' -ForegroundColor Cyan
                    $snapshot=Get-Snapshot $CandidateCapture.Item $ref -AllowQuarantine -ShowProgress
                    if ($snapshot.EntryID -cne $unknown[0] -or $snapshot.FolderID -cne $folderID -or
                        $snapshot.Fingerprint -cne $CandidateCapture.Fingerprint) { throw 'Unjournalled quarantine item differs from the verified plan.' }
                    $CandidateCapture.Snapshot=$snapshot
                    Write-Host 'Карантин: отпечаток неучтённого письма совпал с планом.' -ForegroundColor Green
                }
            } elseif ($null -ne $CandidateCapture.Item) { throw 'Unexpected captured item without an extra identity.' }
            } # end reconciliation-specific checks; inventory reports discrepancies instead
        } elseif ($ProbeEntryIDs.Count -gt 0) {
            $ids=@(Get-TableProbeMatches -RawIDs $rawIDs -ProbeIDs $ProbeEntryIDs -CompareID {
                param($raw,$probe)
                $Namespace.CompareEntryIDs($raw,$probe)
            })
        }
        if ([int]$table.GetRowCount() -ne $count -or [int]$items.Count -ne $count -or $rawIDs.Count -ne $count) {
            throw 'Folder item count changed during reconciliation.'
        }
        Write-Host "${Label}: проверка ID завершена за $([Math]::Round($clock.Elapsed.TotalSeconds,1)) с." -ForegroundColor Green
        return $ids
    } catch {
        throw "${Label}: не удалось подтвердить идентификаторы. $($_.Exception.Message)"
    } finally {
        if ($null -ne $CandidateCapture) {
            Release-Com $CandidateCapture.Item
            $CandidateCapture.Item=$null
        }
        Release-Com $column; Release-Com $columns; Release-Com $table; Release-Com $items
    }
}
# Read-only settling guard. An equal count alone is not evidence of equal
# content: compare the full canonical ID sets (ignoring enumeration order).
function Test-SameQuarantineIDs([string[]]$Left,[string[]]$Right) {
    $a=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $b=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in $Left) { if ([string]::IsNullOrWhiteSpace($id) -or -not $a.Add($id)) { return $false } }
    foreach ($id in $Right) { if ([string]::IsNullOrWhiteSpace($id) -or -not $b.Add($id)) { return $false } }
    return $a.SetEquals($b)
}
function Wait-QuarantineIdentitySnapshot {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][scriptblock]$ReadSnapshot,
        [scriptblock]$AcceptSnapshot,
        [ValidateRange(1,20)][int]$MaxAttempts=8,
        [ValidateRange(2,10)][int]$RequiredConsecutive=3,
        [ValidateRange(0,60)][int]$DelaySeconds=10
    )
    if ($MaxAttempts -lt $RequiredConsecutive) { throw 'Invalid stabilization attempt budget.' }
    $previous=$null; $consecutive=0; $lastReason=''
    for ($attempt=1; $attempt -le $MaxAttempts; $attempt++) {
        if ($attempt -gt 1) { Start-Sleep -Seconds $DelaySeconds }
        try {
            $snapshot=& $ReadSnapshot
            $childCount=0
            if ($null -eq $snapshot -or 'IDs' -notin $snapshot.PSObject.Properties.Name -or
                'ChildCount' -notin $snapshot.PSObject.Properties.Name -or $snapshot.IDs -isnot [string[]] -or
                -not (Test-SameQuarantineIDs $snapshot.IDs $snapshot.IDs) -or
                -not [int]::TryParse([string]$snapshot.ChildCount,[ref]$childCount) -or $childCount -lt 0) {
                throw 'Invalid identity snapshot.'
            }
            $accepted=$true
            if ($AcceptSnapshot) { $accepted=& $AcceptSnapshot $snapshot }
            if ($accepted -isnot [bool] -or -not $accepted) {
                $lastReason='Live IDs or child folders differ from the expected post-move state.'
                $previous=$null; $consecutive=0
                Write-Warning ("Сверка {0}/{1}: состав карантина ещё отличается от ожидаемого; ждём." -f $attempt,$MaxAttempts)
                continue
            }
            if ($null -ne $previous -and $snapshot.ChildCount -eq $previous.ChildCount -and
                (Test-SameQuarantineIDs $snapshot.IDs $previous.IDs)) {
                $consecutive++
            } else { $consecutive=1 }
            $previous=$snapshot
            $lastReason='Not enough consecutive equal identity snapshots.'
            Write-Host ("Сверка {0}/{1}: элементов {2}, совпадающих последовательных снимков {3}/{4}." -f $attempt,$MaxAttempts,$snapshot.IDs.Count,$consecutive,$RequiredConsecutive) -ForegroundColor Cyan
            if ($consecutive -ge $RequiredConsecutive) { return $snapshot }
        } catch {
            $lastReason=$_.Exception.Message
            $previous=$null; $consecutive=0
            Write-Warning "Сверка $attempt/$MaxAttempts не завершена: $lastReason"
        }
    }
    throw "Состав карантина не стабилизировался за $MaxAttempts попыток. $lastReason"
}
# Reopen the exact folder and obtain a fresh table on every sample. No mail
# content, attachment, or mutation is involved. Keep no COM object in a sample.
function Get-QuarantineIdentitySnapshot($Namespace,$FolderRow,[string[]]$KnownIDs,[int]$ExpectedCount=-1) {
    $folder=$null; $children=$null; $items=$null
    try {
        $folder=Get-ExactFolder $Namespace $FolderRow.QuarantineFolderID $FolderRow.StoreID $FolderRow.Quarantine
        if (-not (Test-QuarantinePath -FolderPath $FolderRow.Quarantine)) { throw 'Unexpected quarantine scope.' }
        $children=$folder.Folders
        $count=[int]$children.Count
        if ($ExpectedCount -ge 0) {
            $items=$folder.Items
            $actualCount=[int]$items.Count
            Release-Com $items; $items=$null
            if ($actualCount -ne $ExpectedCount) { throw "Outlook: $actualCount элементов, ожидается $ExpectedCount. Ждём обновления." }
        }
        $ids=@(Get-FolderEntryIDs -Folder $folder -Label 'Карантин' -Namespace $Namespace -KnownEntryIDs $KnownIDs -ResolveUnmatched -InventoryOnly)
        if ([int]$children.Count -ne $count -or [string]$folder.EntryID -cne $FolderRow.QuarantineFolderID -or
            [string]$folder.StoreID -cne $FolderRow.StoreID -or [string]$folder.FolderPath -cne $FolderRow.Quarantine) {
            throw 'Folder identity or child count changed during stabilization.'
        }
        return [pscustomobject]@{ IDs=[string[]]$ids; ChildCount=$count }
    } finally { Release-Com $items; Release-Com $children; Release-Com $folder }
}
function Resolve-QuarantineMove {
    [CmdletBinding()]
    param($Namespace,$Journal,$PlanRow)
    if ($Journal.Pending.Count -ne 1) { throw 'Exactly one pending move is required.' }
    $p=$Journal.Pending[0]
    if ($p.StoreID -cne $PlanRow.StoreID -or $p.OldEntryID -cne $PlanRow.EntryID -or
        $p.KeepEntryID -cne $PlanRow.KeepEntryID -or $p.MessageID -cne $PlanRow.MessageID -or $p.Group -cne [string]$PlanRow.Group -or
        $p.OriginalFolderID -cne $PlanRow.OriginalFolderID -or $p.OriginalFolder -cne $PlanRow.Folder) {
        throw 'Pending journal record does not match the verified plan.'
    }
    $source=$null; $quarantine=$null; $keeper=$null; $sourceItem=$null
    $candidateCapture=[pscustomobject]@{ EntryID=''; Item=$null; Snapshot=$null; MessageID=$p.MessageID; Fingerprint=$PlanRow.Fingerprint; ObservedMessageID=''; DeferredReason='' }
    try {
        Write-Host '[1/5] Проверяем идентификаторы исходной папки и карантина...' -ForegroundColor Cyan
        $source=Get-ExactFolder $Namespace $p.OriginalFolderID $p.StoreID $p.OriginalFolder
        Write-Host 'Исходная папка подтверждена; открываем папку карантина...' -ForegroundColor Cyan
        $quarantine=Get-ExactFolder $Namespace $p.QuarantineFolderID $p.StoreID $p.Quarantine
        if ((Test-QuarantinePath -FolderPath $p.OriginalFolder) -or -not (Test-QuarantinePath -FolderPath $p.Quarantine)) { throw 'Unexpected folder scope.' }
        $known=@((@($Journal.Completed)+@($Journal.CopyOnly)) | Where-Object { $_.StoreID -ceq $p.StoreID -and $_.QuarantineFolderID -ceq $p.QuarantineFolderID } |
            ForEach-Object { $_.NewEntryID })
        Write-Host '[2/5] Сверяем карантин с журналом...' -ForegroundColor Cyan
        $live=@(Get-FolderEntryIDs -Folder $quarantine -Label 'Карантин' -Namespace $Namespace -KnownEntryIDs $known -ResolveUnmatched -CandidateCapture $candidateCapture)
        if (-not [string]::IsNullOrWhiteSpace($candidateCapture.DeferredReason)) {
            # No classification or journal repair: only a filtered plan can be produced.
            return [pscustomobject]@{
                Status='Deferred'; Reason=$candidateCapture.DeferredReason
                UnknownEntryID=$candidateCapture.EntryID; ObservedMessageID=$candidateCapture.ObservedMessageID
                KnownCount=$known.Count; LiveCount=$live.Count
            }
        }
        Write-Host '[3/5] Проверяем два исходных письма непосредственно по ID...' -ForegroundColor Cyan
        # The table can expose short-term or alternate IDs. Direct lookup plus exact folder/ID is positive evidence.
        $keepRef=[pscustomobject]@{ EntryID=$p.KeepEntryID; StoreID=$p.StoreID; Folder=$p.OriginalFolder; MessageID=$p.MessageID }
        if ($null -ne $candidateCapture.Snapshot -and $candidateCapture.EntryID -ieq $p.KeepEntryID) {
            throw 'The designated keeper is the unjournalled quarantine item; reconciliation stopped.'
        }
        $keeper=$Namespace.GetItemFromID($p.KeepEntryID,$p.StoreID)
        if ($null -eq $keeper) { throw 'Direct keeper lookup returned no item.' }
        $sourceRef=[pscustomobject]@{ EntryID=$p.OldEntryID; StoreID=$p.StoreID; Folder=$p.OriginalFolder; MessageID=$p.MessageID }
        $sourceLookupSucceeded=$false
        $sourcePresent=$false
        $oldAtDestination=$false
        if ($null -ne $candidateCapture.Snapshot -and $candidateCapture.EntryID -ieq $p.OldEntryID) {
            # Same permanent ID is already confirmed at the destination: do not reopen it.
            $oldAtDestination=$true
            Write-Host 'Старый ID уже подтверждён в карантине; проверим отсутствие в исходной папке без повторного открытия.' -ForegroundColor Cyan
        } else {
            try {
                $sourceItem=$Namespace.GetItemFromID($p.OldEntryID,$p.StoreID)
                $sourceLookupSucceeded=($null -ne $sourceItem)
            } catch { Write-Warning 'Прямой поиск спорного письма не завершился успешно; проверим таблицу через CompareEntryIDs.' }
        }
        if ($sourceLookupSucceeded) {
            $parent=$null
            try {
                $parent=$sourceItem.Parent
                if ([string]$sourceItem.EntryID -cne $p.OldEntryID -or [string]$parent.StoreID -cne $p.StoreID) {
                    throw 'Direct source lookup returned a different identity or store.'
                }
                if ([string]$parent.EntryID -ceq $p.OriginalFolderID -and [string]$parent.FolderPath -ceq $p.OriginalFolder) {
                    $sourcePresent=$true
                    Write-Host 'Спорное исходное письмо найдено непосредственно в исходной папке. Обход всей исходной папки не требуется.' -ForegroundColor Green
                } elseif ([string]$parent.EntryID -ceq $p.QuarantineFolderID -and [string]$parent.FolderPath -ceq $p.Quarantine) {
                    $oldAtDestination=$true
                    Write-Host 'Старый ID открывает письмо в карантине; проверим отсутствие в исходной папке.' -ForegroundColor Cyan
                } else { throw 'Direct source lookup returned an unexpected parent folder.' }
            } finally { Release-Com $parent }
        }
        if ($sourcePresent) {
            $sourceIDs=@($p.OldEntryID)
        } else {
            Release-Com $sourceItem; $sourceItem=$null
            Write-Host 'Прямое наличие в исходной папке не подтверждено. Проверяем все табличные ID методом Outlook CompareEntryIDs.' -ForegroundColor Cyan
            $sourceIDs=@(Get-FolderEntryIDs -Folder $source -Label 'Исходная папка' -Namespace $Namespace -ProbeEntryIDs @($p.KeepEntryID,$p.OldEntryID))
            if ($p.KeepEntryID -notin $sourceIDs) { throw 'Keeper identity could not be established in the source table.' }
            if ($p.OldEntryID -in $sourceIDs) { throw 'Source table identifies the old item but direct evidence conflicts; reconciliation stopped.' }
        }
        $evidence=Get-MoveEvidence -KnownQuarantineIDs $known -LiveQuarantineIDs $live -LiveSourceIDs $sourceIDs -OldEntryID $p.OldEntryID
        if ($oldAtDestination -and ($evidence.Status -cne 'MovedCandidate' -or $evidence.NewEntryID -ine $p.OldEntryID)) {
            throw 'Direct old ID in quarantine does not match the unique unjournalled item.'
        }
        Write-Host "Состояние по идентификаторам: $($evidence.Status). Это ещё не итог." -ForegroundColor Cyan
        Write-Host '[4/5] Проверяем сохраняемое письмо...' -ForegroundColor Cyan
        $keepSnapshot=Get-Snapshot $keeper $keepRef -ShowProgress
        if ($keepSnapshot.Fingerprint -cne $PlanRow.Fingerprint -or $keepSnapshot.FolderID -cne $p.OriginalFolderID) { throw 'Keeper changed after audit.' }
        Write-Host '[5/5] Проверяем спорное письмо и дополнительную копию (если имеется)...' -ForegroundColor Cyan
        if ($evidence.Status -cin @('MovedCandidate','CopyCandidate')) {
            Write-Host 'Используем отпечаток письма, полученный при сверке таблицы карантина. Повторное открытие не требуется.' -ForegroundColor Cyan
            $snapshot=$candidateCapture.Snapshot
            if ($null -eq $snapshot -or $snapshot.EntryID -cne $evidence.NewEntryID -or
                $snapshot.FolderID -cne $p.QuarantineFolderID -or $snapshot.Fingerprint -cne $PlanRow.Fingerprint) { throw 'Unjournalled quarantine item lacks a verified captured fingerprint.' }
            if ($evidence.Status -ceq 'CopyCandidate') {
                Write-Host 'Проверяем содержимое найденного исходного письма для CopyOnly...' -ForegroundColor Cyan
                if (-not $sourcePresent -or $null -eq $sourceItem) { throw 'Missing direct evidence for CopyOnly.' }
                $sourceSnapshot=Get-Snapshot $sourceItem $sourceRef -ShowProgress
                if ($sourceSnapshot.FolderID -cne $p.OriginalFolderID -or $sourceSnapshot.Fingerprint -cne $PlanRow.Fingerprint) {
                    throw 'Source item differs from the verified plan; cannot classify CopyOnly.'
                }
                return [pscustomobject]@{ Status='CopyOnly'; NewEntryID=$snapshot.EntryID; KnownCount=$known.Count; LiveCount=$live.Count }
            }
            return [pscustomobject]@{ Status='Moved'; NewEntryID=$snapshot.EntryID; KnownCount=$known.Count; LiveCount=$live.Count }
        }
        if (-not $sourcePresent -or $null -eq $sourceItem) { throw 'Missing direct evidence for NotMoved.' }
        $snapshot=Get-Snapshot $sourceItem $sourceRef -ShowProgress
        if ($snapshot.FolderID -cne $p.OriginalFolderID -or $snapshot.Fingerprint -cne $PlanRow.Fingerprint) { throw 'Original moving item changed after audit.' }
        return [pscustomobject]@{ Status='NotMoved'; NewEntryID=''; KnownCount=$known.Count; LiveCount=$live.Count }
    } finally { Release-Com $sourceItem; Release-Com $keeper; Release-Com $quarantine; Release-Com $source }
}
