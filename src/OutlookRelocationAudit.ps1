# Read-only search for equivalent mail after a keeper's saved identity becomes unavailable.
# This is evidence of an equivalent currently visible item, not proof of the old identity.
function Convert-RelocationTableArray($Data,[int]$Count) {
    if ($Count -lt 1 -or $Data -isnot [Array] -or $Data.Rank -ne 2) {
        throw 'Unexpected Message-ID table array dimensions.'
    }
    $columnFirst=($Data.GetLength(0) -eq 2 -and $Data.GetLength(1) -eq $Count)
    $rowFirst=($Data.GetLength(0) -eq $Count -and $Data.GetLength(1) -eq 2)
    if (-not ($columnFirst -or $rowFirst)) { throw 'Unexpected Message-ID table array dimensions.' }
    $a=$Data.GetLowerBound(0); $b=$Data.GetLowerBound(1)
    if ($columnFirst -and $rowFirst) {
        # A square 2x2 array has ambiguous orientation. Outlook EntryIDs are hex strings.
        # Resolve only when exactly one interpretation has two valid EntryIDs; otherwise fall back.
        $hexPattern='^(?:[0-9A-Fa-f]{2})+$'
        $colValid=([string]($Data.GetValue($a,$b)) -match $hexPattern -and [string]($Data.GetValue($a,$b+1)) -match $hexPattern)
        $rowValid=([string]($Data.GetValue($a,$b)) -match $hexPattern -and [string]($Data.GetValue($a+1,$b)) -match $hexPattern)
        if ($colValid -eq $rowValid) { throw 'Ambiguous 2x2 Message-ID table orientation.' }
        $columnFirst=$colValid
    }
    $seen=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    for ($i=0; $i -lt $Count; $i++) {
        if ($columnFirst) {
            $id=$Data.GetValue($a,$b+$i); $mid=$Data.GetValue($a+1,$b+$i)
        } else {
            $id=$Data.GetValue($a+$i,$b); $mid=$Data.GetValue($a+$i,$b+1)
        }
        if ($id -isnot [string] -or [string]::IsNullOrWhiteSpace($id) -or -not $seen.Add($id)) {
            throw 'Invalid or duplicate table EntryID.'
        }
        if ($mid -is [string] -and -not [string]::IsNullOrWhiteSpace($mid)) {
            [pscustomobject]@{ EntryID=$id; MessageID=$mid.Trim() }
        }
    }
}

function Test-EquivalentKeeperSnapshot($Snapshot,$PlanRow) {
    return ([string]$Snapshot.StoreID -ceq [string]$PlanRow.StoreID -and
        [string]$Snapshot.MessageID -ceq [string]$PlanRow.MessageID -and
        [string]$Snapshot.Fingerprint -ceq [string]$PlanRow.Fingerprint -and
        -not [string]::IsNullOrWhiteSpace([string]$Snapshot.EntryID) -and
        -not [string]::IsNullOrWhiteSpace([string]$Snapshot.FolderID) -and
        -not [string]::IsNullOrWhiteSpace([string]$Snapshot.Folder) -and
        -not (Test-QuarantinePath -FolderPath ([string]$Snapshot.Folder)))
}

function Find-EquivalentKeepers {
    param($Namespace,[object[]]$Requests,$CleanupScopes=$null,[string]$TempDirectory=$tempDir)
    $issues=[System.Collections.Generic.List[object]]::new()
    $folderCount=0
    function Add-RelocationIssue([string]$StoreID,[string]$Folder,[string]$Reason) {
        $issues.Add([pscustomobject][ordered]@{ StoreID=$StoreID; Folder=(Safe-Cell $Folder); Reason=(Safe-Cell $Reason) })
    }

    function Test-RelocationCandidate($Item,$Context,[string]$Path,[string]$FolderID,[string]$MessageID) {
        $parent=$null
        try {
            if ($null -eq $Item -or [int]$Item.Class -ne 43) { return }
            if (-not $MessageID) {
                try { $MessageID=[string](Get-MessageID $Item) }
                catch { Add-RelocationIssue $Context.StoreID $Path 'Message-ID элемента недоступен.'; return }
            }
            if (-not $MessageID -or -not $Context.ByMessageID.ContainsKey($MessageID)) { return }
            $targets=@($Context.ByMessageID[$MessageID] | Where-Object { -not $_.Found })
            if (-not $targets.Count) { return }
            $parent=$Item.Parent
            if ([string]$parent.EntryID -cne $FolderID -or [string]$parent.StoreID -cne $Context.StoreID -or
                [string]$parent.FolderPath -cne $Path) { throw 'Candidate parent is not the searched physical folder.' }
            $id=[string]$Item.EntryID
            $ref=[pscustomobject]@{ EntryID=$id; StoreID=$Context.StoreID; Folder=$Path; MessageID=$MessageID }
            # Do NOT pass -AllowQuarantine. Recheck live Message-ID and all fingerprint fields.
            $snapshot=Get-Snapshot $Item $ref -TempDirectory $TempDirectory
            if ($snapshot.FolderID -cne $FolderID) { throw 'Candidate folder identity changed.' }
            foreach ($target in $targets) {
                if (-not $target.Found -and (Test-EquivalentKeeperSnapshot $snapshot $target.PlanRow)) {
                    if ($null -ne $CleanupScopes -and ($snapshot.EntryID -ceq $target.QuarantineEntryID -or
                        -not (Test-CleanupKeeperFolder $snapshot.Folder $snapshot.FolderID $snapshot.StoreID $CleanupScopes[$Context.StoreID]))) { continue }
                    $target.Found=$true
                    $target.FoundEntryID=$snapshot.EntryID
                    $target.FoundFolder=$snapshot.Folder
                    $target.FoundFolderID=$snapshot.FolderID
                    $Context.Remaining--
                }
            }
        } catch { Add-RelocationIssue $Context.StoreID $Path $_.Exception.Message }
        finally { Release-Com $parent }
    }

    function Search-RelocationFolder($Folder,$Context,[switch]$IsRoot) {
        $path=''; $folderID=''; $pa=$null; $children=$null; $table=$null
        $columns=$null; $entryColumn=$null; $midColumn=$null
        try {
            if ($Context.Remaining -le 0) { return }
            $path=[string]$Folder.FolderPath
            $folderID=[string]$Folder.EntryID
            if ([string]$Folder.StoreID -cne $Context.StoreID -or [string]::IsNullOrWhiteSpace($folderID)) {
                throw 'Unexpected store/folder identity.'
            }
            if ((Test-QuarantinePath -FolderPath $path) -or $Context.Excluded.Contains($folderID)) { return }
            if ($null -ne $CleanupScopes -and -not (Test-CleanupKeeperFolder $path $folderID $Context.StoreID $CleanupScopes[$Context.StoreID])) { return }
            if (-not $Context.Visited.Add($folderID)) { return }
            if (-not $IsRoot) {
                try {
                    $pa=$Folder.PropertyAccessor
                    $folderType=[int]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x36010003')
                    if ($folderType -eq 2 -or ($null -ne $CleanupScopes -and $folderType -ne 1)) { return }
                } catch {
                    # Do not assume a folder is physical if its type cannot be read.
                    Add-RelocationIssue $Context.StoreID $path "Не удалось подтвердить физическую папку: $($_.Exception.Message)"
                    return
                } finally { Release-Com $pa; $pa=$null }
            }
            $Context.Folders++
            if (-not $IsRoot -and [int]$Folder.DefaultItemType -eq 0) {
                Write-Host "Поиск эквивалентов: $path; осталось пар: $($Context.Remaining)" -ForegroundColor Cyan
                $fallback=$false; $tableError=''
                try {
                    $table=$Folder.GetTable('',0)
                    $columns=$table.Columns
                    [void]$columns.RemoveAll()
                    $entryColumn=$columns.Add('EntryID')
                    try { $midColumn=$columns.Add('http://schemas.microsoft.com/mapi/proptag/0x1035001F') }
                    catch { $midColumn=$columns.Add('http://schemas.microsoft.com/mapi/proptag/0x1035001E') }
                    if ([int]$columns.Count -ne 2) { throw 'Message-ID table columns differ from requested columns.' }
                    $count=[int]$table.GetRowCount()
                    if ($count -gt 0) {
                        $data=$table.GetArray($count)
                        $rows=@(Convert-RelocationTableArray $data $count)
                        if (-not $rows.Count) { $fallback=$true; $tableError='В таблице недоступны Message-ID.' }
                        foreach ($row in $rows) {
                            if ($Context.Remaining -le 0) { break }
                            if (-not $Context.ByMessageID.ContainsKey($row.MessageID)) { continue }
                            $targets=@($Context.ByMessageID[$row.MessageID] | Where-Object { -not $_.Found })
                            if (-not $targets.Count) { continue }
                            $item=$null
                            try {
                                # Table-scoped ID: open it while this table is still live.
                                $item=$Namespace.GetItemFromID($row.EntryID,$Context.StoreID)
                                if ($null -eq $item) { throw 'Table item unavailable.' }
                                Test-RelocationCandidate $item $Context $path $folderID $row.MessageID
                            } catch {
                                # Some providers expose IDs that cannot be reopened even while the table lives.
                                $fallback=$true; $tableError=$_.Exception.Message
                            } finally { Release-Com $item }
                        }
                    }
                    if ([int]$table.GetRowCount() -ne $count) { throw 'Folder table count changed during search.' }
                } catch { $fallback=$true; $tableError=$_.Exception.Message }
                finally { Release-Com $midColumn; Release-Com $entryColumn; Release-Com $columns; Release-Com $table }
                if ($fallback -and $Context.Remaining -gt 0) {
                    Write-Host "Таблица недоступна полностью ($tableError); резервный поиск по элементам папки." -ForegroundColor Cyan
                    $items=$null
                    try {
                        $items=$Folder.Items; $count=[int]$items.Count
                        for ($i=1; $i -le $count; $i++) {
                            if ($Context.Remaining -le 0) { break }
                            if ($i % 250 -eq 0) { Write-Host "Резервный поиск: $i / $count" -ForegroundColor Cyan }
                            $item=$null
                            try { $item=$items.Item($i); Test-RelocationCandidate $item $Context $path $folderID '' }
                            catch { Add-RelocationIssue $Context.StoreID $path $_.Exception.Message }
                            finally { Release-Com $item }
                        }
                        if ([int]$items.Count -ne $count) { throw 'Folder item count changed during fallback.' }
                    } catch { Add-RelocationIssue $Context.StoreID $path "Таблица: $tableError; резервный поиск: $($_.Exception.Message)" }
                    finally { Release-Com $items }
                }
            }
            if ($Context.Remaining -le 0) { return }
            $children=$Folder.Folders
            for ($i=1; $i -le [int]$children.Count; $i++) {
                if ($Context.Remaining -le 0) { break }
                $child=$null
                try { $child=$children.Item($i); Search-RelocationFolder $child $Context }
                catch { Add-RelocationIssue $Context.StoreID $path $_.Exception.Message }
                finally { Release-Com $child }
            }
        } catch { Add-RelocationIssue $Context.StoreID $path $_.Exception.Message }
        finally { Release-Com $children }
    }

    $byStore=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($request in $Requests) {
        $storeID=[string]$request.PlanRow.StoreID
        if (-not $byStore.ContainsKey($storeID)) {
            $byStore.Add($storeID,[System.Collections.Generic.List[object]]::new())
        }
        $byStore[$storeID].Add($request)
    }
    foreach ($storeID in $byStore.Keys) {
        $store=$null; $root=$null
        $targets=$byStore[$storeID]
        $context=[pscustomobject]@{
            StoreID=$storeID; Remaining=$targets.Count; Folders=0
            Excluded=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            Visited=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            ByMessageID=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
        }
        foreach ($target in $targets) {
            $mid=[string]$target.PlanRow.MessageID
            if (-not $context.ByMessageID.ContainsKey($mid)) {
                $context.ByMessageID.Add($mid,[System.Collections.Generic.List[object]]::new())
            }
            $context.ByMessageID[$mid].Add($target)
        }
        try {
            $store=$Namespace.GetStoreFromID($storeID)
            if ($null -eq $store -or [string]$store.StoreID -cne $storeID) { throw 'Original store is unavailable.' }
            # Exclude standard Deleted Items, Outbox, Drafts, Junk and Sync Issues (including descendants).
            # Deleted Items exclusion is mandatory; other defaults may be absent in some stores.
            foreach ($kind in @(3,4,16,23,20)) {
                $excludedFolder=$null
                try {
                    $excludedFolder=$store.GetDefaultFolder($kind)
                    if ($null -eq $excludedFolder) {
                        if ($kind -eq 3) { throw 'Deleted Items unavailable.' }
                        continue
                    }
                    if ([string]$excludedFolder.StoreID -cne $storeID -or
                        [string]::IsNullOrWhiteSpace([string]$excludedFolder.EntryID)) { throw 'Default folder identity unavailable.' }
                    [void]$context.Excluded.Add([string]$excludedFolder.EntryID)
                } catch {
                    if ($kind -eq 3) { throw 'Не удалось надёжно исключить папку «Удалённые»; поиск в хранилище остановлен.' }
                    # Fail closed for optional defaults on COM errors rather than search an unknown trash/junk scope.
                    if ($kind -in @(4,16,23)) { throw "Не удалось подтвердить исключение стандартной папки (тип $kind)." }
                    Add-RelocationIssue $storeID '' $_.Exception.Message
                } finally { Release-Com $excludedFolder }
            }
            $root=$store.GetRootFolder()
            if ($null -eq $root) { throw 'Store root unavailable.' }
            Search-RelocationFolder $root $context -IsRoot
        } catch { Add-RelocationIssue $storeID '' $_.Exception.Message }
        finally { Release-Com $root; Release-Com $store }
        $folderCount+=$context.Folders
    }
    return [pscustomobject]@{ Folders=$folderCount; Issues=$issues.ToArray() }
}
