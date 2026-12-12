#Requires -Version 5.1
<#
.SYNOPSIS
Opens trusted synthetic ReferenceScenarios output in isolated Word and Excel instances.
.DESCRIPTION
Run on an interactive Windows host with Office installed. Supply only the output of the
reporting consumer for the built-in RegionalSales scenarios. No repair mode or resave is requested.
The original files stay read-only. Exports and the native application record go to a new directory.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $InputDirectory,
    [Parameter(Mandatory)][string] $OutputDirectory,
    [ValidateSet('Word', 'Excel')][string[]] $Applications = @('Excel','Word'),
    [switch] $OpenOnly
)
$ErrorActionPreference = 'Stop'
if (Get-Process WINWORD, EXCEL -ErrorAction SilentlyContinue) { throw 'Close Word and Excel before isolated qualification.' }
$folders = @(Get-ChildItem -LiteralPath $InputDirectory -Directory | Where-Object {
    (Test-Path -LiteralPath (Join-Path $_.FullName 'Report.docx')) -and (Test-Path -LiteralPath (Join-Path $_.FullName 'Report.xlsx'))
})
if (!$folders.Count) { throw 'No generated Office document pairs found.' }
$output = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$results = foreach ($name in $Applications) {
    $app = $null
    try {
        $app = New-Object -ComObject "$name.Application"
        $app.Visible = $false
        $app.AutomationSecurity = 3
        if ($name -eq 'Excel') {
            $app.DisplayAlerts = $false
            $app.EnableEvents = $false
        } else {
            $app.DisplayAlerts = 0
        }
        foreach ($folder in $folders) {
            $doc = $null
            $sheet = $null
            $pdf = [IO.Path]::Combine($output, $folder.Name + '-' + $name + '.pdf')
            Write-Host "$name $($folder.Name)"
            try {
                if ($name -eq 'Excel') {
                    $doc = $app.Workbooks.Open((Join-Path $folder.FullName 'Report.xlsx'), 0, $true)
                    $sheet = $doc.Worksheets.Item(1)
                    if ($sheet.UsedRange.Find('Regional sales') -eq $null) { throw 'Report heading missing.' }
                    $count = [int]$doc.Worksheets.Count
                    if (!$OpenOnly) { $doc.ExportAsFixedFormat(0, $pdf) }
                } else {
                    $doc = $app.Documents.Open([IO.Path]::Combine($folder.FullName, 'Report.docx'), $false, $true, $false)
                    if ($doc.Content.Text -notmatch 'Regional sales') { throw 'Report heading missing.' }
                    if (!$OpenOnly) {
                        [void]$doc.Repaginate()
                        $doc.ExportAsFixedFormat($pdf, 17)
                    }
                    $count = [int]$doc.Tables.Count
                }
                if (!$OpenOnly -and (Get-Item -LiteralPath $pdf).Length -eq 0) { throw 'Empty native output.' }
                [pscustomobject]@{
                    Application = $name
                    Version = [string]$app.Version
                    Build = [string]$app.Build
                    Scenario = $folder.Name
                    SheetsOrTables = $count
                    Pdf = if ($OpenOnly) { $null } else { (Get-FileHash -LiteralPath $pdf).Hash }
                }
            } finally {
                if ($null -ne $sheet) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet) }
                if ($null -ne $doc) {
                    try { $doc.Close(0) } finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc) }
                }
            }
        }
    } finally {
        if ($null -ne $app) {
            try { $app.Quit() } finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
        }
    }
}
$results | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $output 'office.json') -Encoding UTF8
