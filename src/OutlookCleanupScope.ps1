# Shared live scope for cleanup and finalization.
function New-CleanupStoreScope($Namespace,[string]$StoreID,$QuarantineRows) {
    $store=$null; $dest=$null; $success=$false
    try {
        $store=$Namespace.GetStoreFromID($StoreID)
        if ($null -eq $store -or [string]$store.StoreID -cne $StoreID) { throw 'Исходное хранилище недоступно.' }
        $scope=[pscustomobject]@{
            StoreID=$StoreID; Destination=$null; DestinationID=''; DestinationPath=''
            ExcludedIDs=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            ExcludedPaths=[System.Collections.Generic.List[string]]::new()
        }
        foreach ($r in $QuarantineRows) {
            if ($r.StoreID -ceq $StoreID) {
                if ($scope.ExcludedIDs.Add([string]$r.QuarantineFolderID)) { $scope.ExcludedPaths.Add([string]$r.Quarantine) }
            }
        }
        foreach ($kind in @(3,4,16,23,20)) {
            $folder=$null
            try {
                try { $folder=$store.GetDefaultFolder($kind) }
                catch { if ($kind -eq 20) { continue } else { throw } }
                if ($null -eq $folder) { if ($kind -eq 3) { throw 'Папка «Удалённые» недоступна.' } else { continue } }
                $id=[string]$folder.EntryID; $path=[string]$folder.FolderPath
                if ([string]$folder.StoreID -cne $StoreID -or -not $id -or -not $path -or (Test-QuarantinePath -FolderPath $path)) { throw 'Невозможно подтвердить стандартную папку хранилища.' }
                if ($kind -eq 3) {
                    if ($scope.ExcludedIDs.Contains($id)) { throw 'Папка назначения совпала с карантином.' }
                    $dest=$folder; $folder=$null
                    $scope.Destination=$dest; $scope.DestinationID=$id; $scope.DestinationPath=$path
                }
                if ($scope.ExcludedIDs.Add($id)) { $scope.ExcludedPaths.Add($path) }
            } finally { Release-Com $folder }
        }
        if ($null -eq $dest) { throw 'Не удалось определить «Удалённые».' }
        $success=$true
        return $scope
    } finally {
        if (-not $success) { Release-Com $dest }
        Release-Com $store
    }
}
