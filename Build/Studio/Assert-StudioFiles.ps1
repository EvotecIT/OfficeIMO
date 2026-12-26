<#
.SYNOPSIS
Checks that downloaded release files are the ones the release run started with.
.DESCRIPTION
A draft can change while its checks run. The run records the digest of every file at the start, each check compares
its downloads with that record, and publishing compares the draft with it again.
#>
param([Parameter(Mandatory)][string] $Root, [Parameter(Mandatory)][string] $Snapshot)
$ErrorActionPreference = 'Stop'
$files = ($Snapshot | ConvertFrom-Json -AsHashtable).files
$downloads = @(Get-ChildItem -LiteralPath $Root -File)
if ($downloads.Count -eq 0) { throw "No files in $Root." }
foreach ($file in $downloads) {
    if ("sha256:$((Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash.ToLowerInvariant())" -cne $files[$file.Name]) {
        throw "$($file.Name) is not the file this run started with."
    }
}
Write-Host "$($downloads.Count) files match the start of this run."
