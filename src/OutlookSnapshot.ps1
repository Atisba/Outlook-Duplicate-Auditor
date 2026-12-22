# Shared, read-only Outlook snapshot functions.
function Release-Com($Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
}
function Hash-Text([string]$Text) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { [Convert]::ToBase64String($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text))) }
    finally { $sha.Dispose() }
}
function Safe-Cell([string]$Value) {
    if ($Value -match '^\s*[=+@-]' -or $Value -match '^[\t\r\n]') { return "'" + $Value }
    return $Value
}
function Get-MessageID($Item) {
    $pa = $null
    try {
        $pa = $Item.PropertyAccessor
        try { return ([string]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001F')).Trim() }
        catch { return ([string]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001E')).Trim() }
    } finally { Release-Com $pa }
}
function Get-OptionalProperty($Accessor, [string]$Tag) {
    try { return [string]$Accessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/' + $Tag) }
    catch { return '' }
}
function Get-Snapshot {
    param($Item, $Reference, [switch]$AllowQuarantine, [switch]$ShowProgress, [string]$TempDirectory=$tempDir)
    $parent = $null; $attachments = $null; $custom = $null; $recipients = $null
    try {
        if ($ShowProgress) { Write-Host '  Читаем свойства письма и проверяем папку...' -ForegroundColor Cyan }
        if ([int]$Item.Class -ne 43 -or [string]$Item.MessageClass -cne 'IPM.Note') { throw 'Необычный тип письма (подписанное/шифрованное или другое).' }
        if ([int]$Item.DownloadState -ne 1) { throw 'Письмо не загружено полностью.' }
        $parent = $Item.Parent
        if ((Test-QuarantinePath -FolderPath ([string]$parent.FolderPath)) -ne [bool]$AllowQuarantine) { throw 'Folder is not in the expected original/quarantine scope.' }
        if ([string]$parent.FolderPath -cne [string]$Reference.Folder -or [string]$parent.StoreID -cne [string]$Reference.StoreID) {
            throw 'Папка письма отличается от отчёта.'
        }
        if ([string]$Item.EntryID -cne [string]$Reference.EntryID) { throw 'EntryID изменился.' }
        $mid = Get-MessageID $Item
        if ([string]::IsNullOrWhiteSpace($mid) -or $mid -cne [string]$Reference.MessageID) { throw 'Message-ID изменился.' }
        # Preserve marked/flagged and custom-property items rather than implicitly dropping metadata.
        if ([bool]$Item.IsMarkedAsTask -or -not [string]::IsNullOrWhiteSpace([string]$Item.FlagRequest) -or [bool]$Item.ReminderSet) { throw 'Письмо с флагом, задачей или напоминанием: требуется ручная проверка.' }
        $custom = $Item.UserProperties
        if ([int]$custom.Count -gt 0) { throw 'Письмо с пользовательскими свойствами.' }
        $format = [int]$Item.BodyFormat
        if ($format -notin @(1,2)) { throw 'RTF или неизвестный формат: ручная проверка.' }
        if ($ShowProgress) { Write-Host '  Читаем HTML...' -ForegroundColor Cyan }
        $htmlHash = ''
        if ($format -eq 2) { $htmlHash = Hash-Text ([string]$Item.HTMLBody) }
        $attachmentList = @()
        $attachments = $Item.Attachments
        $attachmentCount=[int]$attachments.Count
        if ($ShowProgress) { Write-Host "  Вложений: $attachmentCount" -ForegroundColor Cyan }
        for ($i=1; $i -le $attachmentCount; $i++) {
            $a = $null; $pa = $null; $tempFile = $null
            try {
                $a = $attachments.Item($i)
                if ([int]$a.Type -ne 1) { throw 'Вложение не является обычным встроенным файлом.' }
                # Never use the original filename as a filesystem path.
                if ([string]::IsNullOrWhiteSpace($TempDirectory) -or -not [IO.Path]::IsPathRooted($TempDirectory) -or -not [IO.Directory]::Exists($TempDirectory)) {
                    throw 'ATTACHMENT_TEMP: временная папка не существует или путь не абсолютный.'
                }
                $tempFile = [IO.Path]::Combine($TempDirectory, ([Guid]::NewGuid().ToString('N') + '.bin'))
                if ($ShowProgress) { Write-Host "  Вложение $i/${attachmentCount}: сохраняем временную копию..." -ForegroundColor Cyan }
                try {
                    $a.SaveAsFile($tempFile)
                    if (-not [IO.File]::Exists($tempFile)) { throw 'Outlook не создал временный файл.' }
                } catch {
                    $dirExists=[IO.Directory]::Exists($TempDirectory)
                    throw "ATTACHMENT_SAVE: вложение $i/${attachmentCount}; папка существует: $dirExists; длина пути: $($tempFile.Length); HRESULT: $($_.Exception.HResult); $($_.Exception.Message)"
                }
                if ($ShowProgress) { Write-Host "  Вложение $i/${attachmentCount}: SHA-256..." -ForegroundColor Cyan }
                $hash = (Get-FileHash -LiteralPath $tempFile -Algorithm SHA256).Hash
                $pa = $a.PropertyAccessor
                $attachmentList += [pscustomobject][ordered]@{
                    Name = [string]$a.FileName
                    DisplayName = [string]$a.DisplayName
                    Position = [int]$a.Position
                    Length = (Get-Item -LiteralPath $tempFile).Length
                    SHA256 = $hash
                    ContentID = (Get-OptionalProperty $pa '0x3712001F')
                    ContentLocation = (Get-OptionalProperty $pa '0x3713001F')
                }
            } finally {
                Release-Com $pa; Release-Com $a
                if ($tempFile -and (Test-Path -LiteralPath $tempFile)) { Remove-Item -LiteralPath $tempFile -Force }
            }
        }
        if ([int]$attachments.Count -ne $attachmentCount) { throw 'Количество вложений изменилось во время проверки.' }
        if ($ShowProgress) { Write-Host '  Читаем получателей, текст и метаданные...' -ForegroundColor Cyan }
        $recipientList = @()
        $recipients = $Item.Recipients
        for ($ri=1; $ri -le [int]$recipients.Count; $ri++) {
            $r = $null
            try {
                $r = $recipients.Item($ri)
                $recipientList += [pscustomobject][ordered]@{ Type=[int]$r.Type; Address=[string]$r.Address; Name=[string]$r.Name }
            } finally { Release-Com $r }
        }
        $fields = [ordered]@{
            ID = $mid; Class = [string]$Item.MessageClass; Subject = [string]$Item.Subject
            Sender = [string]$Item.SenderEmailAddress; SenderName = [string]$Item.SenderName
            To = [string]$Item.To; CC = [string]$Item.CC; BCC = [string]$Item.BCC; Recipients = $recipientList
            Sent = ([datetime]$Item.SentOn).ToUniversalTime().Ticks
            Format = $format; TextHash = (Hash-Text ([string]$Item.Body)); HtmlHash = $htmlHash
            Attachments = $attachmentList
            UnRead = [bool]$Item.UnRead; Categories = [string]$Item.Categories
            Importance = [int]$Item.Importance; Sensitivity = [int]$Item.Sensitivity
        }
        return [pscustomobject]@{
            EntryID = [string]$Item.EntryID; StoreID = [string]$parent.StoreID
            Folder = [string]$parent.FolderPath; FolderID = [string]$parent.EntryID
            MessageID = $mid; Bytes = [long]$Item.Size
            Received = ([datetime]$Item.ReceivedTime).ToUniversalTime()
            Fingerprint = (Hash-Text ($fields | ConvertTo-Json -Compress -Depth 8))
        }
    } finally { Release-Com $recipients; Release-Com $custom; Release-Com $attachments; Release-Com $parent }
}
