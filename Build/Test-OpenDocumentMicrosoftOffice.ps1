<#
.SYNOPSIS
Opens generated ODT, ODS, and ODP artifacts with installed Microsoft Office desktop applications.

.DESCRIPTION
Runs an opt-in Windows interoperability smoke test through Word, Excel, and PowerPoint COM automation. Files are opened read-only with macros disabled and are not added to recent-file lists. This script reports automation failures; it does not replace an interactive repair-prompt check before release.

.PARAMETER ArtifactPath
Directory containing the generated OpenDocument package artifacts.

.EXAMPLE
./Build/Test-OpenDocumentMicrosoftOffice.ps1 -ArtifactPath ./Artifacts/OpenDocument
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $ArtifactPath
)

$resolvedPath = (Resolve-Path -LiteralPath $ArtifactPath -ErrorAction Stop).Path
$files = @(Get-ChildItem -LiteralPath $resolvedPath -File | Where-Object Extension -In '.odt', '.ods', '.odp')
if ($files.Count -eq 0) {
    throw "No ODT, ODS, or ODP files were found in '$resolvedPath'."
}

function Close-ComObject {
    param([object] $InputObject)
    if ($null -ne $InputObject -and [System.Runtime.InteropServices.Marshal]::IsComObject($InputObject)) {
        [void] [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($InputObject)
    }
}

# PowerPoint is single-instance, and COM can attach to an Office instance that is already open. Quit only an
# instance this script started and put back the macro setting of one it did not.
function Test-OfficeRunning {
    param([string] $ProcessName)
    @(Get-Process -Name $ProcessName -ErrorAction SilentlyContinue).Count -gt 0
}

function Close-OfficeApplication {
    param([object] $Application, [bool] $Owned, [object] $PreviousSecurity, [scriptblock] $Quit)
    if ($null -eq $Application) { return }
    if ($Owned) {
        & $Quit $Application
    } elseif ($null -ne $PreviousSecurity) {
        $Application.AutomationSecurity = $PreviousSecurity
    }
}

$word = $null
$excel = $null
$powerPoint = $null
$ownsWord = $false
$ownsExcel = $false
$ownsPowerPoint = $false
$wordSecurity = $null
$excelSecurity = $null
$powerPointSecurity = $null
try {
    $odtFiles = @($files | Where-Object Extension -EQ '.odt')
    if ($odtFiles.Count -gt 0) {
        $ownsWord = -not (Test-OfficeRunning 'WINWORD')
        $word = New-Object -ComObject Word.Application
        if ($ownsWord) {
            $word.Visible = $false
            $word.DisplayAlerts = 0
        }
        $wordSecurity = $word.AutomationSecurity
        $word.AutomationSecurity = 3
        foreach ($file in $odtFiles) {
            $document = $null
            try {
                $document = $word.Documents.Open($file.FullName, $false, $true, $false)
            } finally {
                if ($null -ne $document) { $document.Close(0) }
                Close-ComObject $document
            }
        }
    }

    $odsFiles = @($files | Where-Object Extension -EQ '.ods')
    if ($odsFiles.Count -gt 0) {
        $ownsExcel = -not (Test-OfficeRunning 'EXCEL')
        $excel = New-Object -ComObject Excel.Application
        if ($ownsExcel) {
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
        }
        $excelSecurity = $excel.AutomationSecurity
        $excel.AutomationSecurity = 3
        foreach ($file in $odsFiles) {
            $workbook = $null
            try {
                $workbook = $excel.Workbooks.Open($file.FullName, 0, $true)
            } finally {
                if ($null -ne $workbook) { $workbook.Close($false) }
                Close-ComObject $workbook
            }
        }
    }

    $odpFiles = @($files | Where-Object Extension -EQ '.odp')
    if ($odpFiles.Count -gt 0) {
        $ownsPowerPoint = -not (Test-OfficeRunning 'POWERPNT')
        $powerPoint = New-Object -ComObject PowerPoint.Application
        $powerPointSecurity = $powerPoint.AutomationSecurity
        $powerPoint.AutomationSecurity = 3
        foreach ($file in $odpFiles) {
            $presentation = $null
            try {
                $presentation = $powerPoint.Presentations.Open($file.FullName, $true, $true, $false)
            } finally {
                if ($null -ne $presentation) { $presentation.Close() }
                Close-ComObject $presentation
            }
        }
    }

    Write-Host "Microsoft Office opened $($files.Count) OpenDocument files without an automation error."
} finally {
    Close-OfficeApplication $word $ownsWord $wordSecurity { param($app) $app.Quit(0) }
    Close-OfficeApplication $excel $ownsExcel $excelSecurity { param($app) $app.Quit() }
    Close-OfficeApplication $powerPoint $ownsPowerPoint $powerPointSecurity { param($app) $app.Quit() }
    Close-ComObject $word
    Close-ComObject $excel
    Close-ComObject $powerPoint
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
