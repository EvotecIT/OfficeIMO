#requires -Version 5.1
<#
.SYNOPSIS
Creates the native Project task-note fixture and its MSPDI export.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

$ErrorActionPreference = 'Stop'
if (Get-Process WINPROJ -ErrorAction SilentlyContinue) { throw 'Use a session without Microsoft Project open.' }
$directory = (New-Item -ItemType Directory -Force -Path $OutputDirectory).FullName
$mpp = [IO.Path]::Combine($directory, 'Workshop.mpp')
$xml = [IO.Path]::Combine($directory, 'Workshop.xml')
$missing = [Type]::Missing
$app = New-Object -ComObject MSProject.Application
try {
    $app.AutomationSecurity = 3
    $app.DisplayAlerts = $false
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Project did not accept ForceDisable.' }
    if (!$app.FileNew()) { throw 'Project did not create a new file.' }
    $project = $app.ActiveProject
    try {
        $project.ProjectStart = [datetime]'2026-02-02T08:00:00'
        [void]$app.ProjectSummaryInfo($missing, 'Workshop inventory', 'Synthetic fixture', 'OfficeIMO', 'OfficeIMO', 'OfficeIMO')
        $count = $project.Tasks.Add('Count stock')
        $count.Manual = $false
        $count.Duration = 480
        $verify = $project.Tasks.Add('Verify stock')
        $verify.Manual = $false
        $verify.Duration = 240
        $verify.Predecessors = [string]$count.ID
        $verify.Notes = 'Check birch and maple separately.'
        [void]$app.CalculateProject()
        if (!$app.FileSaveAs($mpp, 0, $false, $missing, $missing, $missing, $missing, $missing, $missing, 'MSProject.MPP')) {
            throw 'Microsoft Project did not save the MPP.'
        }
    } finally {
        [void]$app.FileCloseEx(0)
    }
    if (!$app.FileOpenEx($mpp, $true)) { throw 'Project did not reopen the MPP.' }
    try {
        $readback = $app.ActiveProject.Tasks.Item(2).Notes
        if (!$app.FileSaveAs($xml, 0, $false, $missing, $missing, $missing, $missing, $missing, $missing, 'MSProject.XML')) {
            throw 'Microsoft Project did not export MSPDI.'
        }
    } finally {
        [void]$app.FileCloseEx(0)
    }
    [ordered]@{
        Application = 'Microsoft Project'
        Version = [string]$app.Version
        Build = (Get-Item (Join-Path $app.Path 'WINPROJ.EXE')).VersionInfo.FileVersion
        Note = $readback
        MppSha256 = (Get-FileHash -LiteralPath $mpp).Hash.ToLowerInvariant()
        XmlSha256 = (Get-FileHash -LiteralPath $xml).Hash.ToLowerInvariant()
    } | ConvertTo-Json | Set-Content -Encoding ASCII (Join-Path $directory 'provenance.json')
} finally {
    $app.Quit(0)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
