# Live Outlook helpers. Folder MoveTo is deliberately used instead of Delete.
function Test-FinalizationRootAbsent($Namespace,$FolderRow) {
    $store=$null; $root=$null; $children=$null
    try {
        $store=$Namespace.GetStoreFromID($FolderRow.StoreID)
        if ($null -eq $store -or [string]$store.StoreID -cne $FolderRow.StoreID) { throw 'Хранилище недоступно.' }
        $root=$store.GetRootFolder(); $children=$root.Folders
        $count=[int]$children.Count
        for ($i=1; $i -le $count; $i++) {
            $child=$null
            try {
                $child=$children.Item($i)
                if ([string]$child.StoreID -cne $FolderRow.StoreID -or -not [string]$child.EntryID -or -not [string]$child.FolderPath) { throw 'Не удалось прочитать корневую папку.' }
                if ([string]$child.EntryID -ieq $FolderRow.QuarantineFolderID -or [string]$child.FolderPath -ieq $FolderRow.Quarantine) { return $false }
            } finally { Release-Com $child }
        }
        if ([int]$children.Count -ne $count) { throw 'Изменилось число корневых папок.' }
        return $true
    } finally { Release-Com $children; Release-Com $root; Release-Com $store }
}
function Get-FinalizationRootFolder($Namespace,$FolderRow) {
    $store=$null; $root=$null; $folder=$null; $parent=$null; $owned=$false; $pa=$null
    try {
        $folder=Get-ExactFolder $Namespace $FolderRow.QuarantineFolderID $FolderRow.StoreID $FolderRow.Quarantine
        if (-not (Test-QuarantinePath -FolderPath ([string]$folder.Name)) -or -not (Test-QuarantinePath -FolderPath ([string]$folder.FolderPath))) { throw 'Папка не является карантином.' }
        $store=$Namespace.GetStoreFromID($FolderRow.StoreID); $root=$store.GetRootFolder(); $parent=$folder.Parent
        if ([string]$store.StoreID -cne $FolderRow.StoreID -or [string]$parent.EntryID -cne [string]$root.EntryID -or
            [string]$parent.StoreID -cne $FolderRow.StoreID) { throw 'Карантин не находится непосредственно в корне исходного хранилища.' }
        $pa=$folder.PropertyAccessor
        if ([int]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x36010003') -ne 1) { throw 'Папка карантина не физическая.' }
        $owned=$true
        return $folder
    } finally {
        Release-Com $pa; Release-Com $parent; Release-Com $root; Release-Com $store
        if (-not $owned) { Release-Com $folder }
    }
}
function Test-FinalizationEmptyFolder($Folder) {
    $items=$null; $children=$null; $table=$null
    try {
        $items=$Folder.Items; $children=$Folder.Folders; $table=$Folder.GetTable('',0)
        return ([int]$items.Count -eq 0 -and [int]$children.Count -eq 0 -and [int]$table.GetRowCount() -eq 0 -and
            [int]$items.Count -eq 0 -and [int]$children.Count -eq 0)
    } finally { Release-Com $table; Release-Com $children; Release-Com $items }
}
# Returns exact named child (COM object) or null; duplicate/partial results are errors.
function Get-FinalizationNamedChild($Folder,[string]$Name) {
    $children=$null; $found=$null; $owned=$false
    try {
        $children=$Folder.Folders; $count=[int]$children.Count
        for ($i=1; $i -le $count; $i++) {
            $child=$null
            try {
                $child=$children.Item($i)
                if ([string]$child.Name -ieq $Name) {
                    if ($null -ne $found) { throw 'Неоднозначное имя дочерней папки.' }
                    $found=$child; $child=$null
                }
            } finally { Release-Com $child }
        }
        if ([int]$children.Count -ne $count) { throw 'Состав дочерних папок изменился.' }
        $owned=$true
        return $found
    } finally { Release-Com $children; if (-not $owned) { Release-Com $found } }
}
function Test-FinalizationFolderEligible($Journal,$Cleanup,$State,$FolderRow) {
    $key=Get-FinalizationFolderKey $FolderRow
    if ($null -ne $State.Pending -or $State.Retired.ContainsKey($key)) { return $false }
    # Keep any folder with pending original moves, copy-only records or
    # outstanding cleanup, even if currently empty.
    foreach ($r in @(@($Journal.Completed)+@($Journal.CopyOnly)+@($Journal.Pending))) {
        if ((Get-FinalizationFolderKey $r) -ine $key) { continue }
        if ($r.State -cne 'Moved' -or (Get-CleanupAuditStatus $Cleanup $r) -cne 'Completed') { return $false }
    }
    return $true
}
