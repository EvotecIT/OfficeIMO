#Requires -Version 7.0
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

$ErrorActionPreference = 'Stop'
$directory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $directory) {
    throw 'Choose a new output directory to protect existing captures.'
}

$formulas = [ordered]@{
    Early = [ordered]@{
        A1 = '=NOW()'
        A2 = '=NOW()'
        A3 = '=TODAY()'
        A4 = '=NOW()-NOW()'
        A5 = '=INT(NOW())-TODAY()'
        A6 = '=A1-Late!A1'
        A7 = '=RANDBETWEEN(7,7)'
        A8 = '=A7+1'
    }
    Late = [ordered]@{
        A1 = '=NOW()'
        A2 = '=TODAY()'
        A3 = '=A1-Early!A1'
    }
}

function Release-ComObject($Object) {
    if ($null -ne $Object) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
    }
}

Add-Type -Name ExcelProcess -Namespace Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out uint processId);
'@
$existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$workbooks = $null
$ownsExcel = $false
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32] $excelProcessId = 0
    [void][Native.ExcelProcess]::GetWindowThreadProcessId([IntPtr] $excel.Hwnd, [ref] $excelProcessId)
    if ($excelProcessId -eq 0 -or $excelProcessId -in $existingExcelIds) {
        throw 'COM did not supply a new, identifiable Excel process.'
    }
    $ownsExcel = $true
    Write-Host "Owned Excel PID $excelProcessId"
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbooks = $excel.Workbooks
    if ($workbooks.Count -ne 0) {
        throw 'The dedicated Excel instance opened a startup workbook.'
    }

    $fileVersion = (Get-Process -Id $excelProcessId).MainModule.FileVersionInfo
    $record = [ordered]@{
        excelVersion = [string] $excel.Version
        excelBuild = [string] $excel.Build
        executableVersion = $fileVersion.FileVersion
        installedPlatform = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).Platform
        windowsLocale = (Get-Culture).Name
        windowsTimeZone = [TimeZoneInfo]::Local.Id
        calculationMode = 'manual'
        calculateBeforeSave = $false
        passes = @()
    }
    New-Item -ItemType Directory -Path $directory | Out-Null
    foreach ($epoch in 1900, 1904) {
        $workbook = $null
        $sheets = $null
        $early = $null
        $late = $null
        try {
            $workbook = $workbooks.Add(-4167) # xlWBATWorksheet
            $excel.Calculation = -4135 # xlCalculationManual
            $excel.CalculateBeforeSave = $false
            $workbook.Date1904 = $epoch -eq 1904
            $workbook.RemovePersonalInformation = $true
            $sheets = $workbook.Worksheets
            $early = $sheets.Item(1)
            $early.Name = 'Early'
            $late = $sheets.Add([Type]::Missing, $early, 1, -4167)
            $late.Name = 'Late'
            if ($early.Index -ne 1 -or $late.Index -ne 2) {
                throw 'Expected Early before its precedent Late.'
            }
            foreach ($sheet in $early, $late) {
                foreach ($address in $formulas[$sheet.Name].Keys) {
                    $cell = $sheet.Range($address)
                    try {
                        $cell.Formula = $formulas[$sheet.Name][$address]
                    } finally {
                        Release-ComObject $cell
                    }
                }
            }

            foreach ($pass in 1, 2) {
                if ($pass -eq 2) {
                    Start-Sleep -Milliseconds 2500
                }
                if ($workbooks.Count -ne 1 -or $excel.Calculation -ne -4135 -or $excel.CalculateBeforeSave) {
                    throw 'The calculation environment changed.'
                }
                $started = [DateTimeOffset]::Now
                $excel.CalculateFullRebuild()
                $ended = [DateTimeOffset]::Now
                if ($excel.CalculationState -ne 0) {
                    throw 'Excel did not report xlDone after CalculateFullRebuild.'
                }
                $values = [ordered]@{}
                foreach ($sheet in $early, $late) {
                    foreach ($address in $formulas[$sheet.Name].Keys) {
                        $cell = $sheet.Range($address)
                        try {
                            $value = $cell.Value2
                            $values["$($sheet.Name)!$address"] = [ordered]@{
                                type = $value.GetType().FullName
                                invariant = $value.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
                            }
                        } finally {
                            Release-ComObject $cell
                        }
                    }
                }
                $file = "excel-$epoch-pass$pass.xlsx"
                $target = Join-Path $directory $file
                if ($pass -eq 1) {
                    $workbook.SaveAs($target, 51) # xlOpenXMLWorkbook
                } else {
                    $workbook.SaveCopyAs($target)
                }
                $record.passes += [ordered]@{
                    file = $file
                    epoch = $epoch
                    pass = $pass
                    calculationStartedLocal = $started.ToString('o')
                    calculationEndedLocal = $ended.ToString('o')
                    saveCompletedLocal = [DateTimeOffset]::Now.ToString('o')
                    value2 = $values
                }
            }
        } finally {
            try {
                if ($null -ne $workbook) { $workbook.Close($false) }
            } finally {
                foreach ($owned in $late, $early, $sheets, $workbook) {
                    Release-ComObject $owned
                }
            }
        }
    }
    foreach ($passRecord in $record.passes) {
        $path = Join-Path $directory $passRecord.file
        $passRecord.sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    $record | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $directory 'capture.json') -Encoding utf8
} finally {
    try {
        if ($ownsExcel) { $excel.Quit() }
    } finally {
        Release-ComObject $workbooks
        Release-ComObject $excel
    }
}
