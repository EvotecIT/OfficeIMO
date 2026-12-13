#Requires -Version 5.1
<#
.SYNOPSIS
Creates independent PDF and Excel references for the repository's synthetic RegionalSales fixture.
.DESCRIPTION
Run in Windows PowerShell with a trusted local ReportViewer installation. The script accepts only
the pinned fixture and writes into a new directory. No report supplied by a caller is executed.
.PARAMETER AssemblyDirectory
Directory containing the WinForms ReportViewer assemblies and Microsoft.SqlServer.Types.dll.
.PARAMETER Suite
Generate all built-in ledger, aggregate, scope and paper scenarios alongside the base reference.
.PARAMETER OutputDirectory
New directory to receive the exports and producer hashes.
.EXAMPLE
powershell.exe -NoProfile -File ./Build/Reporting/New-ReportViewerReference.ps1 -AssemblyDirectory D:/ReportViewer/lib/net40 -OutputDirectory D:/Scratch/sales-reference
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $AssemblyDirectory,
    [Parameter(Mandatory)][string] $OutputDirectory,
    [switch] $Suite
)
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw 'The ReportViewer WinForms reference producer requires Windows PowerShell 5.1.'
}
$fixtures = Join-Path $PSScriptRoot '../../Sources/OfficeIMO.Reporting.Tests/Fixtures'
$manifest = Get-Content -LiteralPath (Join-Path $fixtures 'RegionalSales.provenance.json') -Raw | ConvertFrom-Json
$fixture = Join-Path $fixtures 'RegionalSales.rdlc'
if ((Get-FileHash -LiteralPath $fixture).Hash -ne $manifest.sha256) {
    throw 'RegionalSales input differs from the producer manifest.'
}
$assemblies = (Resolve-Path -LiteralPath $AssemblyDirectory).ProviderPath
foreach ($library in 'Microsoft.SqlServer.Types', 'Microsoft.ReportViewer.ProcessingObjectModel',
    'Microsoft.ReportViewer.DataVisualization', 'Microsoft.ReportViewer.Common', 'Microsoft.ReportViewer.WinForms') {
    $assembly = [Reflection.Assembly]::LoadFrom((Join-Path $assemblies "$library.dll"))
}
$version = [Diagnostics.FileVersionInfo]::GetVersionInfo($assembly.Location).FileVersion
$folder = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$thread = [Threading.Thread]::CurrentThread
$previousCulture = $thread.CurrentCulture
$previousUi = $thread.CurrentUICulture
$table = [Data.DataTable]::new('Sales')
$viewer = [Microsoft.Reporting.WinForms.LocalReport]::new()
try {
    $thread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo($manifest.producer.locale)
    $thread.CurrentUICulture = $thread.CurrentCulture
    [void]$table.Columns.Add('Region', [string])
    [void]$table.Columns.Add('Amount', [decimal])
    foreach ($row in $manifest.inputs) {
        [void]$table.Rows.Add($row.Region, [decimal]$row.Amount)
    }
    $viewer.ReportPath = (Resolve-Path -LiteralPath $fixture).ProviderPath
    $viewer.DataSources.Add([Microsoft.Reporting.WinForms.ReportDataSource]::new('Sales', $table))
    $formats = [ordered]@{ pdf = 'PDF'; xlsx = 'EXCELOPENXML' }
    $records = foreach ($extension in $formats.Keys) {
        $path = Join-Path $folder "RegionalSales.microsoft.$extension"
        [IO.File]::WriteAllBytes($path, $viewer.Render($formats[$extension]))
        [pscustomobject]@{
            ProducerFileVersion = $version
            InputSha256 = $manifest.sha256
            File = [IO.Path]::GetFileName($path)
            Sha256 = (Get-FileHash -LiteralPath $path).Hash
        }
    }
    $records | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $folder 'producer.json') -Encoding UTF8
    $records
    if ($Suite) {
        . "$PSScriptRoot/ReportViewerScenarios.ps1"
        Write-ReportViewerScenarios -Folder $folder -Template ([IO.File]::ReadAllText($viewer.ReportPath)) -Version $version
    }
} finally {
    $thread.CurrentCulture = $previousCulture
    $thread.CurrentUICulture = $previousUi
    $viewer.Dispose()
    $table.Dispose()
}
