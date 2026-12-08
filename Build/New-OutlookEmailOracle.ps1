#requires -Version 5.1
[CmdletBinding(DefaultParameterSetName = 'Produce')]
param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory, ParameterSetName = 'Produce')][string] $OutlookProfile,
    [Parameter(Mandatory, ParameterSetName = 'Finalize')][switch] $Finalize
)

$ErrorActionPreference = 'Stop'
if ($env:OFFICEIMO_EMAIL_OUTLOOK_INTEROP -ne '1') { throw 'Set OFFICEIMO_EMAIL_OUTLOOK_INTEROP=1.' }

function Get-Hash([string] $Path) {
    (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}

$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
$pst = Join-Path $output 'Workshop.pst'
$manifestPath = Join-Path $output 'observations.json'
[string]$mountedPst = "$output.pending.pst"

if ($Finalize) {
    $manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
    if (Test-Path -LiteralPath $mountedPst) { [IO.File]::Move($mountedPst, $pst) }
    $manifest.PstSha256 = Get-Hash $pst
    $manifest | ConvertTo-Json -Depth 24 | Set-Content -Encoding UTF8 $manifestPath
    return
}

$outlook = Get-Process OUTLOOK -ErrorAction SilentlyContinue
if (-not $outlook) { throw 'Start the account-free Outlook profile first.' }
$app = New-Object -ComObject Outlook.Application
$session = $app.GetNamespace('MAPI')
if ($session.CurrentProfileName -cne $OutlookProfile -or $session.Accounts.Count -ne 0) {
    throw 'The supplied profile must be the running account-free Outlook profile.'
}
if (Test-Path -LiteralPath $mountedPst) { throw 'The fixture staging PST path must be unused.' }
[void](New-Item -ItemType Directory -Path $output)
$scratch = (New-Item -ItemType Directory -Path (Join-Path $output 'scratch')).FullName
$png = Join-Path $scratch 'badge.png'
$large = Join-Path $scratch 'inventory.bin'
$cidProperty = 'http://schemas.microsoft.com/mapi/proptag/0x3712001F'
$hiddenProperty = 'http://schemas.microsoft.com/mapi/proptag/0x7FFE000B'

# Flagging an item makes Outlook store the default store's entry ID, which contains the
# profile's data file path, in PidTagSwappedToDoStore. Outlook does not let automation delete
# the property, so it is emptied; the fixture's flag data does not depend on it.
function Clear-ToDoStoreReference($Item) {
    $Item.PropertyAccessor.SetProperty('http://schemas.microsoft.com/mapi/proptag/0x0E2C0102', [byte[]]@())
    $Item.Save()
}

function Assert-NoProfilePath([string] $File, [string] $ProfilePath) {
    if ([string]::IsNullOrWhiteSpace($ProfilePath)) { return }
    $binary = [Text.Encoding]::GetEncoding(28591)
    $data = $binary.GetString([IO.File]::ReadAllBytes($File))
    foreach ($encoding in [Text.Encoding]::Unicode, [Text.Encoding]::UTF8) {
        $needle = $binary.GetString($encoding.GetBytes($ProfilePath))
        if ($data.IndexOf($needle, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
            throw "$([IO.Path]::GetFileName($File)) contains the Outlook profile's data file path."
        }
    }
}

function Read-Attachment($Attachment) {
    $file = Join-Path $scratch ([guid]::NewGuid().ToString('N') + $(if ($Attachment.Type -eq 5) { '.msg' } else { '.bin' }))
    $Attachment.SaveAsFile($file)
    $record = [pscustomobject][ordered]@{
        Name = $Attachment.FileName
        Method = [int]$Attachment.Type
    }
    if ($Attachment.Type -eq 5) {
        $record | Add-Member -NotePropertyName DisplayName -NotePropertyValue $Attachment.DisplayName
        $record | Add-Member -NotePropertyName ExportSha256 -NotePropertyValue (Get-Hash $file)
        Remove-Item -LiteralPath $file
    } else {
        try {
            $record | Add-Member -NotePropertyName Length -NotePropertyValue (Get-Item -LiteralPath $file).Length
            $record | Add-Member -NotePropertyName Sha256 -NotePropertyValue (Get-Hash $file)
            $contentId = $null
            try { $contentId = $Attachment.PropertyAccessor.GetProperty($cidProperty) } catch {}
            $record | Add-Member -NotePropertyName ContentId -NotePropertyValue $contentId
        } finally { Remove-Item -LiteralPath $file }
    }
    $record
}

function Save-MailToFixtureFolder($Item, $Folder) {
    $Item.Save()
    if ([string]$Item.Parent.EntryID -cne [string]$Folder.EntryID) {
        $Item = $Item.Move($Folder)
    }
    $Item
}

function Read-Item($Item) {
    $record = [ordered]@{
        Subject = [string]$Item.Subject
        Class = [string]$Item.MessageClass
        Body = [string]$Item.Body
        Categories = [string]$Item.Categories
        Attachments = @(foreach ($attachment in $Item.Attachments) { Read-Attachment $attachment })
    }
    switch ($Item.MessageClass) {
        'IPM.Note' {
            $record.BodyFormat = [int]$Item.BodyFormat
            if ($Item.BodyFormat -eq 2) { $record.HasHtml = $Item.HTMLBody.Contains('Workshop stock') }
            if ($Item.BodyFormat -eq 3) { $record.HasRtfBold = [Text.Encoding]::ASCII.GetString($Item.RTFBody).Contains('\b ') }
            try { $record.FlagStatus = [int]$Item.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x10900003') } catch { $record.FlagStatus = 0 }
            $record.FlagRequest = [string]$Item.FlagRequest
            $record.UnRead = [bool]$Item.UnRead
        }
        'IPM.Appointment' {
            $record.Location = [string]$Item.Location
            $record.StartUtc = $Item.StartUTC.ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) + 'Z'
            $record.EndUtc = $Item.EndUTC.ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) + 'Z'
            $record.MeetingStatus = [int]$Item.MeetingStatus
        }
        'IPM.Contact' {
            $record.GivenName = [string]$Item.FirstName
            $record.Surname = [string]$Item.LastName
            $record.Email = [string]$Item.Email1Address
            $record.Company = [string]$Item.CompanyName
        }
        'IPM.Task' {
            $record.PercentComplete = [int]$Item.PercentComplete
            $record.Status = [int]$Item.Status
            $record.Due = $Item.DueDate.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
        }
    }
    [pscustomobject]$record
}

$root = $null
$version = [string]$app.Version
try {
    # All writes target the new Unicode PST. Locate it by exact path rather than by a default folder.
    Write-Verbose "Creating a new Unicode PST at $mountedPst."
    $session.AddStoreEx([string]$mountedPst, 2)
    Write-Verbose 'The fixture PST is mounted.'

    foreach ($store in $session.Stores) {
        if ([string]$store.FilePath -eq $mountedPst) { $root = $store.GetRootFolder(); break }
    }
    if ($null -eq $root) { throw 'Outlook did not attach the new PST.' }
    Write-Verbose 'Creating folders in the dedicated store.'
    $mail = $root.Folders.Add('Workshop Messages', 6)
    $calendar = $root.Folders.Add('Workshop Calendar', 9)
    $contacts = $root.Folders.Add('Workshop Contacts', 10)
    $tasks = $root.Folders.Add('Workshop Tasks', 13)

    Add-Type -AssemblyName System.Drawing
    $bitmap = [Drawing.Bitmap]::new(8, 8)
    try {
        for ($x = 0; $x -lt 8; $x++) {
            for ($y = 0; $y -lt 8; $y++) {
                $color = if ($x -lt 4) { [Drawing.Color]::DarkBlue } else { [Drawing.Color]::Goldenrod }
                $bitmap.SetPixel($x, $y, $color)
            }
        }
        $bitmap.Save($png, [Drawing.Imaging.ImageFormat]::Png)
    } finally { $bitmap.Dispose() }
    $bytes = New-Object byte[] (2 * 1024 * 1024)
    [Random]::new(139).NextBytes($bytes)
    [IO.File]::WriteAllBytes($large, $bytes)

    $item = $mail.Items.Add(0)
    $item.BodyFormat = 1
    $item.Subject = 'Stock ' + [char]0x0141 + [char]0x00F3 + [char]0x0064 + [char]0x017A + ' ' + [char]0x6797
    $item.Body = "Birch and maple were counted." + [Environment]::NewLine + 'Verify the totals.'
    $item.Categories = 'Workshop, Inventory'
    $item.Save()
    $item.PropertyAccessor.SetProperty('http://schemas.microsoft.com/mapi/proptag/0x10900003', [int]2)
    $item.PropertyAccessor.SetProperty('http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/8530001F', 'Verify stock')
    $item.UnRead = $true
    $item = Save-MailToFixtureFolder $item $mail
    Clear-ToDoStoreReference $item
    $item.SaveAs((Join-Path $output 'plain.msg'), 9)
    $item.Close(1)

    $item = $mail.Items.Add(0)
    $item.BodyFormat = 2
    $item.Subject = 'Workshop inline and attached'
    $item.HTMLBody = '<html><body><p><strong>Workshop stock</strong></p><img src="cid:workshop-badge@fixtures.invalid"></body></html>'
    $item.Save()
    $inline = $item.Attachments.Add($png, 1, 0)
    $inline.PropertyAccessor.SetProperty($cidProperty, 'workshop-badge@fixtures.invalid')
    $inline.PropertyAccessor.SetProperty($hiddenProperty, $true)
    [void]$item.Attachments.Add($png, 1)
    [void]$item.Attachments.Add($large, 1)
    $item = Save-MailToFixtureFolder $item $mail
    $item.SaveAs((Join-Path $output 'html.msg'), 9)
    $item.Close(1)

    $item = $mail.Items.Add(0)
    $item.BodyFormat = 2
    $item.Subject = 'Workshop rich text'
    $item.HTMLBody = '<html><body><p>Workshop <strong>count</strong></p><p>Check the shelves.</p></body></html>'
    $item.BodyFormat = 3
    $item = Save-MailToFixtureFolder $item $mail
    $item.SaveAs((Join-Path $output 'rtf.msg'), 9)
    $item.Close(1)

    $child = $null
    for ($level = 3; $level -ge 0; $level--) {
        $item = $mail.Items.Add(0)
        $item.BodyFormat = 1
        $item.Subject = "Workshop nested $level"
        $item.Body = "Nested level $level"
        $item.Save()
        if ($child) {
            [void]$item.Attachments.Add($child, 5)
            $item.Save()
            $child.Close(1)
        }
        $child = Save-MailToFixtureFolder $item $mail
    }
    $child.SaveAs((Join-Path $output 'nested.msg'), 9)
    $child.Close(1)

    $item = $calendar.Items.Add(1)
    $item.Subject = 'Workshop calendar'
    $item.Body = 'Review the count sheets.'
    $item.Location = 'Birch room'
    $item.StartUTC = [datetime]::new(2026, 8, 10, 9, 0, 0)
    $item.EndUTC = [datetime]::new(2026, 8, 10, 10, 0, 0)
    $item.ReminderSet = $false
    $item.Save()
    $item.SaveAs((Join-Path $output 'appointment.msg'), 9)
    $item.Close(1)

    # Outlook cannot create a MeetingItem directly. Store an unsent fixture with the meeting
    # request class and let Outlook identify it on reopen.
    $item = $mail.Items.Add(0)
    $item.Subject = 'Workshop meeting request'
    $item.Body = 'Please review the count sheets.'
    $item.MessageClass = 'IPM.Schedule.Meeting.Request'
    $item = Save-MailToFixtureFolder $item $mail
    $item.SaveAs((Join-Path $output 'meeting-request.msg'), 9)
    $item.Close(1)

    $item = $contacts.Items.Add(2)
    $item.FirstName = 'Jun'
    $item.LastName = 'Klein'
    $item.Subject = 'Jun Klein'
    $item.CompanyName = 'Workshop Inventory'
    $item.Email1Address = 'jun.klein@fixtures.invalid'
    $item.Body = 'Synthetic stock contact.'
    $item.Save()
    $item.SaveAs((Join-Path $output 'contact.msg'), 9)
    $item.Close(1)

    $item = $tasks.Items.Add(3)
    $item.Subject = 'Workshop review task'
    $item.Body = 'Check the maple tally.'
    $item.DueDate = [datetime]::new(2026, 8, 12)
    $item.PercentComplete = 40
    $item.ReminderSet = $false
    $item.Save()
    $item.SaveAs((Join-Path $output 'task.msg'), 9)
    $item.Close(1)

    Write-Verbose 'Reopening saved MSG artifacts through Outlook.'
    foreach ($file in Get-ChildItem -LiteralPath $output -Filter '*.msg') {
        Assert-NoProfilePath $file.FullName $session.DefaultStore.FilePath
    }
    $messages = @(foreach ($file in Get-ChildItem -LiteralPath $output -Filter '*.msg') {
        Write-Verbose ("Reading " + $file.Name)
        $hash = Get-Hash $file.FullName
        $item = $session.OpenSharedItem($file.FullName)
        try {
            [pscustomobject]@{ File = $file.Name; Sha256 = $hash; Item = Read-Item $item }
        } finally { $item.Close(1) }
    })
    Write-Verbose 'Reading the new PST folders through Outlook.'
    if ($mail.Items.Count -ne 8) { throw "Expected eight fixture mail items, found $($mail.Items.Count)." }
    $folders = @(foreach ($folder in @($mail, $calendar, $contacts, $tasks)) {
        [pscustomobject]@{
            Name = $folder.Name
            Items = @(for ($index = 1; $index -le $folder.Items.Count; $index++) { Read-Item ($folder.Items.Item($index)) })
        }
    })
} finally {
    if ($root) { $session.RemoveStore($root) }
}

[ordered]@{
    Application = 'Microsoft Outlook (classic)'
    Version = $version
    Build = $outlook.MainModule.FileVersionInfo.FileVersion
    TimeZone = [TimeZoneInfo]::Local.Id
    PstSha256 = $null
    Messages = $messages
    Folders = $folders
    Gaps = @('S/MIME signing requires a signing certificate and private key.', 'S/MIME encryption requires recipient certificates.')
} | ConvertTo-Json -Depth 24 | Set-Content -Encoding UTF8 (Join-Path $output 'observations.json')
