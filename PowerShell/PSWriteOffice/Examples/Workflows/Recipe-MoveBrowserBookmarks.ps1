#Requires -Version 5.1
<#
.SYNOPSIS
    Moves bookmarks from an old PC to a new one.
.DESCRIPTION
    Creates two made-up Edge data folders, OldPC and NewPC, so no browser on this
    computer is read or changed. It backs up both profiles of the old PC, merges
    their bookmarks into the profile of the new PC, and writes the result to an
    HTML file every browser can import.

    For a real move, replace the folders with Get-OfficeBrowserProfile -Browser Edge,
    close the browser on the new PC, and leave out -Confirm:$false.
.PARAMETER OutputDirectory
    Parent directory for a new MoveBrowserBookmarks folder. That folder must not
    already exist so this example cannot overwrite an earlier run.
.EXAMPLE
    ./Recipe-MoveBrowserBookmarks.ps1 -OutputDirectory ./Output
.OUTPUTS
    The bookmarks of the new PC after the move.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
Import-Module PSWriteOffice -ErrorAction Stop

$parent = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
$root = Join-Path $parent 'MoveBrowserBookmarks'
if (Test-Path -LiteralPath $root) {
    throw "The folder '$root' already exists. Choose another OutputDirectory."
}

function New-SampleProfile([string] $Computer, [string] $Folder, [hashtable] $Bookmarks) {
    $path = New-Item -ItemType Directory -Force -Path (Join-Path $root "$Computer/Microsoft/Edge/User Data/$Folder")
    [IO.File]::WriteAllText((Join-Path $path.Parent.FullName 'Local State'), '{}')
    $children = foreach ($title in $Bookmarks.Keys) { @{ type = 'url'; name = $title; url = $Bookmarks[$title] } }
    $file = @{ version = 1; roots = @{
        bookmark_bar = @{ type = 'folder'; name = 'Bookmarks bar'; children = @($children) }
        other = @{ type = 'folder'; name = 'Other bookmarks'; children = @() }
        synced = @{ type = 'folder'; name = 'Mobile bookmarks'; children = @() }
    } }
    [IO.File]::WriteAllText((Join-Path $path.FullName 'Bookmarks'), ($file | ConvertTo-Json -Depth 8))
}
New-SampleProfile OldPC Default @{ 'Intranet' = 'https://intranet.example.com/'; 'Travel' = 'https://travel.example.org/' }
New-SampleProfile OldPC 'Profile 1' @{ 'Invoices' = 'https://invoices.example.net/' }
New-SampleProfile NewPC Default @{ 'Intranet' = 'https://intranet.example.com/' }

# On the old PC
$backupFile = Join-Path $root 'old-pc.zip'
$null = Get-OfficeBrowserProfile -LiteralPath (Join-Path $root 'OldPC/Microsoft/Edge/User Data') |
    Backup-OfficeBrowserProfile -Path $backupFile

# On the new PC
$target = Get-OfficeBrowserProfile -LiteralPath (Join-Path $root 'NewPC/Microsoft/Edge/User Data') | Where-Object IsDefault
$saved = Get-OfficeBrowserProfile -Path $backupFile | Get-OfficeBrowserBookmark | Merge-OfficeBrowserBookmark
$plan = $saved | Restore-OfficeBrowserBookmark -Profile $target -PlanOnly -WarningAction SilentlyContinue
Write-Verbose "$($plan.Changes.Added.Count) bookmarks are new, $($plan.Changes.AlreadyPresent.Count) are already there."
$null = $saved | Restore-OfficeBrowserBookmark -Profile $target -Confirm:$false

$moved = $target | Get-OfficeBrowserBookmark
$moved | Export-OfficeBrowserBookmark -Path (Join-Path $root 'bookmarks.html') -WarningAction SilentlyContinue
$moved.GetBookmarks() | Select-Object FolderPath, Title, Url
