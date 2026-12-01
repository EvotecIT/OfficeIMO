#requires -Version 5.1
<#
.SYNOPSIS
Creates a synthetic Unicode PST using an already running disposable classic Outlook profile.
.DESCRIPTION
Use Windows PowerShell 5.1 in the interactive session that owns Outlook. The fixture
producer verifies the exact profile and that it has no email accounts before adding
the new store. It keeps only the detached PST and its expected-content manifest.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string] $OutlookProfile,

    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string] $OutputPath
)

$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw 'Use Windows PowerShell 5.1 in the running Outlook session.'
}

function Release-OutlookObject {
    param($Value)

    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void] [Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) }
        catch [Runtime.InteropServices.InvalidComObjectException] { }
    }
}

function Get-FixtureStore {
    param($Stores, [string] $ArchivePath)

    for ($index = 1; $index -le $Stores.Count; $index++) {
        $candidate = $Stores.Item($index)
        if ([string]::Equals($candidate.FilePath, $ArchivePath, [StringComparison]::OrdinalIgnoreCase)) {
            return $candidate
        }
        Release-OutlookObject $candidate
    }
    throw 'Classic Outlook did not add the fixture store at the expected path.'
}

function Add-FixtureMessage {
    param($Items, [string] $Subject, [string] $Marker, [bool] $Unread, [bool] $Flagged, [byte[]] $Bytes, [string] $Scratch)

    $item = $attachments = $attachment = $null
    $attachmentPath = Join-Path $Scratch 'payload.bin'
    $readbackPath = Join-Path $Scratch 'observed.bin'
    $unicodeText = "Fixture text $([char]0x0142) $([char]0x03B4)."
    try {
        [IO.File]::WriteAllBytes($attachmentPath, $Bytes)
        $item = $Items.Add('IPM.Note')
        $item.Subject = $Subject
        $item.Body = "$Marker`r`n$unicodeText"
        $item.Save()
        $attachments = $item.Attachments
        $attachment = $attachments.Add($attachmentPath, 1) # olByValue
        $item.UnRead = $Unread
        if ($Flagged) { $item.MarkAsTask(4) } # olMarkNoDate
        $item.Save()
        $attachment.SaveAsFile($readbackPath)
        $observedHash = (Get-FileHash -LiteralPath $readbackPath -Algorithm SHA256).Hash.ToLowerInvariant()
        $expectedHash = (Get-FileHash -LiteralPath $attachmentPath -Algorithm SHA256).Hash.ToLowerInvariant()
        if ([bool] $item.UnRead -ne $Unread -or [bool] $item.IsMarkedAsTask -ne $Flagged -or
            $item.Subject -cne $Subject -or -not $item.Body.Contains($Marker) -or -not $item.Body.Contains($unicodeText) -or
            $attachment.FileName -cne 'payload.bin' -or $observedHash -cne $expectedHash) {
            throw 'Classic Outlook did not retain the requested synthetic message state.'
        }

        [ordered] @{
            Subject = $Subject
            BodyMarker = $Marker
            Read = -not $Unread
            Flagged = $Flagged
            AttachmentName = 'payload.bin'
            AttachmentBytes = $Bytes.Length
            AttachmentSha256 = $observedHash
        }
    } finally {
        Release-OutlookObject $attachment
        Release-OutlookObject $attachments
        Release-OutlookObject $item
        foreach ($path in @($attachmentPath, $readbackPath)) {
            if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) }
        }
    }
}

$outputProvider = $null
$outputDrive = $null
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(
    $OutputPath, [ref] $outputProvider, [ref] $outputDrive)
if ($outputProvider.Name -ne 'FileSystem' -or (Test-Path -LiteralPath $output)) {
    throw 'OutputPath must be a new filesystem directory.'
}
$archiveName = 'outlook-native.pst'
$archive = Join-Path $output $archiveName
$manifestPath = Join-Path $output 'fixture.json'
$parentName = 'MigrationFixture'
$childName = 'Nested'
$emptyName = 'Empty'
$outlook = $session = $accounts = $stores = $store = $root = $rootFolders = $null
$parent = $children = $child = $empty = $parentItems = $childItems = $null
$scratch = $null
$createdOutput = $false
$mountAttempted = $false
$removed = $false
$completed = $false
$originalStoreCount = 0

try {
    $outlook = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application')
    $session = $outlook.GetNamespace('MAPI')
    $accounts = $session.Accounts
    if ($session.CurrentProfileName -cne $OutlookProfile -or $accounts.Count -ne 0) {
        throw 'The running Outlook profile must match OutlookProfile and contain zero email accounts.'
    }
    $version = [string] $outlook.Version
    $sessionId = [Diagnostics.Process]::GetCurrentProcess().SessionId
    $outlookProcess = @(Get-Process -Name OUTLOOK | Where-Object SessionId -eq $sessionId)
    $build = $null
    if ($outlookProcess.Count -eq 1 -and $outlookProcess[0].Path) {
        $build = [Diagnostics.FileVersionInfo]::GetVersionInfo($outlookProcess[0].Path).FileVersion
    }
    $stores = $session.Stores
    $originalStoreCount = $stores.Count

    [void] (New-Item -Path $output -ItemType Directory)
    $createdOutput = $true
    $scratch = Join-Path $output 'attachments'
    [void] [IO.Directory]::CreateDirectory($scratch)
    $mountAttempted = $true
    $session.AddStoreEx($archive, 2) # olStoreUnicode
    $store = Get-FixtureStore $stores $archive
    $root = $store.GetRootFolder()
    $rootFolders = $root.Folders
    $parent = $rootFolders.Add($parentName, 6) # olFolderInbox
    $children = $parent.Folders
    $child = $children.Add($childName, 6)
    $empty = $children.Add($emptyName, 6)
    $parentItems = $parent.Items
    $childItems = $child.Items

    $folders = @(
        [ordered] @{
            Name = $parentName
            Messages = @(
                Add-FixtureMessage $parentItems 'Duplicate subject' 'officeimo-native-one' $false $true ([byte[]] @(0, 1, 25, 255)) $scratch
                Add-FixtureMessage $parentItems 'Duplicate subject' 'officeimo-native-two' $true $false ([byte[]] @(8, 77, 0, 96)) $scratch
            )
        }
        [ordered] @{
            Name = $childName
            Messages = @(Add-FixtureMessage $childItems 'Nested message' 'officeimo-native-three' $false $false ([byte[]] @(0, 2, 4, 8, 16)) $scratch)
        }
        [ordered] @{ Name = $emptyName; Messages = @() }
    )

    foreach ($object in @($childItems, $parentItems, $empty, $child, $children, $parent, $rootFolders)) {
        Release-OutlookObject $object
    }
    $parent = $children = $child = $empty = $parentItems = $childItems = $rootFolders = $null
    $session.RemoveStore($root)
    $removed = $true
    Release-OutlookObject $root
    Release-OutlookObject $store
    $root = $store = $null
    [IO.Directory]::Delete($scratch)
    $scratch = $null

    $manifest = [ordered] @{
        SchemaVersion = 1
        Producer = 'Microsoft Outlook classic'
        OutlookVersion = $version
        OutlookBuild = $build
        ArchiveSha256 = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
        Folders = $folders
    }
    [IO.File]::WriteAllText($manifestPath, ($manifest | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
    $completed = $true
    Get-Item -LiteralPath $archive, $manifestPath
} finally {
    foreach ($object in @($childItems, $parentItems, $empty, $child, $children, $parent, $rootFolders)) {
        Release-OutlookObject $object
    }
    try {
        if ($mountAttempted -and -not $removed -and $stores.Count -gt $originalStoreCount) {
            if ($null -eq $store) { $store = Get-FixtureStore $stores $archive }
            if ($null -eq $root) { $root = $store.GetRootFolder() }
            $session.RemoveStore($root)
        }
    } finally {
        foreach ($object in @($root, $store, $stores, $accounts, $session, $outlook)) {
            Release-OutlookObject $object
        }
    }
    if ($createdOutput -and -not $completed) {
        foreach ($path in @($archive, $manifestPath)) {
            if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) }
        }
        if ($scratch -and [IO.Directory]::Exists($scratch)) { [IO.Directory]::Delete($scratch) }
        [IO.Directory]::Delete($output)
    }
}
