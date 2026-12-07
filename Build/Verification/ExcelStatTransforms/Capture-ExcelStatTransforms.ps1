#Requires -Version 7.0
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

$ErrorActionPreference = 'Stop'
$directory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $directory) {
    throw 'Choose a new output directory to protect existing captures.'
}

# Inputs!A1:A13 hold referenced operands. A6 stays truly blank.
$inputs = [ordered]@{
    A1 = @{ kind = 'number'; value = 0.5 }
    A2 = @{ kind = 'numeric text'; text = '0.5' }
    A3 = @{ kind = 'nonnumeric text'; text = 'abc' }
    A4 = @{ kind = 'boolean'; formula = '=TRUE' }
    A5 = @{ kind = 'boolean'; formula = '=FALSE' }
    A6 = @{ kind = 'true blank' }
    A7 = @{ kind = 'formula empty'; formula = '=""' }
    A8 = @{ kind = 'error'; formula = '=NA()' }
    A9 = @{ kind = 'error'; formula = '=1/0' }
    A10 = @{ kind = 'number'; value = 0 }
    A11 = @{ kind = 'number'; value = -0.5 }
    A12 = @{ kind = 'number'; value = 2 }
    A13 = @{ kind = 'locale-neutral numeric text'; text = '1' }
}

# Function, category, formula. Each formula is written with Range.Formula2.
$cases = @(
    ,@('FISHER', 'typical', '=FISHER(0.5)')
    ,@('FISHER', 'typical', '=FISHER(-0.5)')
    ,@('FISHER', 'typical', '=FISHER(0)')
    ,@('FISHER', 'typical', '=FISHER(0.75)')
    ,@('FISHER', 'domain', '=FISHER(1)')
    ,@('FISHER', 'domain', '=FISHER(-1)')
    ,@('FISHER', 'domain', '=FISHER(1.5)')
    ,@('FISHER', 'domain', '=FISHER(-2)')
    ,@('FISHER', 'near one', '=FISHER(0.999999999999999)')
    ,@('FISHER', 'near one', '=FISHER(-0.999999999999999)')
    ,@('FISHER', 'near one', '=FISHER(0.9999999999999999)')
    ,@('FISHER', 'near one', '=FISHER(1-1E-15)')
    ,@('FISHER', 'near one', '=FISHER(1-2^-52)')
    ,@('FISHER', 'near one', '=FISHER(-1+2^-52)')
    ,@('FISHER', 'near one', '=FISHER(1-2^-53)')
    ,@('FISHER', 'tiny', '=FISHER(1E-20)')
    ,@('FISHER', 'tiny', '=FISHER(-1E-20)')
    ,@('FISHER', 'tiny', '=FISHER(1E-300)')
    ,@('FISHER', 'tiny', '=FISHER(2^-1074)')
    ,@('FISHER', 'error literal', '=FISHER(#N/A)')
    ,@('FISHER', 'error literal', '=FISHER(#DIV/0!)')
    ,@('FISHER', 'error literal', '=FISHER(#REF!)')
    ,@('FISHER', 'precedence', '=FISHER(-0.5^2)')
    ,@('FISHER', 'text literal', '=FISHER("0.5")')
    ,@('FISHER', 'text literal', '=FISHER(" -0.5 ")')
    ,@('FISHER', 'text literal', '=FISHER("50%")')
    ,@('FISHER', 'text literal', '=FISHER("-1E-1")')
    ,@('FISHER', 'text literal', '=FISHER("abc")')
    ,@('FISHER', 'text literal', '=FISHER("")')
    ,@('FISHER', 'boolean literal', '=FISHER(TRUE)')
    ,@('FISHER', 'boolean literal', '=FISHER(FALSE)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A1)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A2)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A3)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A4)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A5)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A6)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A7)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A8)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A12)')
    ,@('FISHER', 'reference', '=FISHER(Inputs!A13)')

    ,@('FISHERINV', 'typical', '=FISHERINV(0.5)')
    ,@('FISHERINV', 'typical', '=FISHERINV(-0.5)')
    ,@('FISHERINV', 'typical', '=FISHERINV(0)')
    ,@('FISHERINV', 'typical', '=FISHERINV(1)')
    ,@('FISHERINV', 'round trip', '=FISHERINV(FISHER(0.75))')
    ,@('FISHERINV', 'tiny', '=FISHERINV(1E-20)')
    ,@('FISHERINV', 'tiny', '=FISHERINV(-1E-20)')
    ,@('FISHERINV', 'saturation', '=FISHERINV(18)')
    ,@('FISHERINV', 'saturation', '=FISHERINV(19)')
    ,@('FISHERINV', 'saturation', '=FISHERINV(20)')
    ,@('FISHERINV', 'saturation', '=FISHERINV(-20)')
    ,@('FISHERINV', 'saturation', '=FISHERINV(355)')
    ,@('FISHERINV', 'saturation', '=FISHERINV(-355)')
    ,@('FISHERINV', 'overflow', '=FISHERINV(710)')
    ,@('FISHERINV', 'overflow', '=FISHERINV(-710)')
    ,@('FISHERINV', 'overflow', '=FISHERINV(1E100)')
    ,@('FISHERINV', 'overflow', '=FISHERINV(-1E100)')
    ,@('FISHERINV', 'overflow', '=FISHERINV(9.99999999999999E307)')
    ,@('FISHERINV', 'error literal', '=FISHERINV(#NUM!)')
    ,@('FISHERINV', 'error literal', '=FISHERINV(#NAME?)')
    ,@('FISHERINV', 'precedence', '=FISHERINV(-2^2)')
    ,@('FISHERINV', 'text literal', '=FISHERINV("0.5")')
    ,@('FISHERINV', 'text literal', '=FISHERINV("1E-20")')
    ,@('FISHERINV', 'text literal', '=FISHERINV("abc")')
    ,@('FISHERINV', 'boolean literal', '=FISHERINV(TRUE)')
    ,@('FISHERINV', 'boolean literal', '=FISHERINV(FALSE)')
    ,@('FISHERINV', 'reference', '=FISHERINV(Inputs!A2)')
    ,@('FISHERINV', 'reference', '=FISHERINV(Inputs!A3)')
    ,@('FISHERINV', 'reference', '=FISHERINV(Inputs!A4)')
    ,@('FISHERINV', 'reference', '=FISHERINV(Inputs!A6)')
    ,@('FISHERINV', 'reference', '=FISHERINV(Inputs!A7)')
    ,@('FISHERINV', 'reference', '=FISHERINV(Inputs!A9)')
    ,@('FISHERINV', 'reference', '=FISHERINV(Inputs!A13)')

    ,@('PHI', 'typical', '=PHI(0)')
    ,@('PHI', 'typical', '=PHI(1)')
    ,@('PHI', 'typical', '=PHI(-1)')
    ,@('PHI', 'typical', '=PHI(0.5)')
    ,@('PHI', 'tiny', '=PHI(1E-20)')
    ,@('PHI', 'tiny', '=PHI(-1E-20)')
    ,@('PHI', 'tail', '=PHI(37.5)')
    ,@('PHI', 'tail', '=PHI(38)')
    ,@('PHI', 'tail', '=PHI(-38)')
    ,@('PHI', 'tail', '=PHI(38.6)')
    ,@('PHI', 'tail', '=PHI(40)')
    ,@('PHI', 'tail', '=PHI(-40)')
    ,@('PHI', 'tail', '=PHI(1E150)')
    ,@('PHI', 'tail', '=PHI(-1E150)')
    ,@('PHI', 'tail', '=PHI(1.4E154)')
    ,@('PHI', 'error literal', '=PHI(#N/A)')
    ,@('PHI', 'error literal', '=PHI(#NULL!)')
    ,@('PHI', 'precedence', '=PHI(-1^2)')
    ,@('PHI', 'text literal', '=PHI("1")')
    ,@('PHI', 'text literal', '=PHI("abc")')
    ,@('PHI', 'boolean literal', '=PHI(TRUE)')
    ,@('PHI', 'boolean literal', '=PHI(FALSE)')
    ,@('PHI', 'reference', '=PHI(Inputs!A2)')
    ,@('PHI', 'reference', '=PHI(Inputs!A3)')
    ,@('PHI', 'reference', '=PHI(Inputs!A4)')
    ,@('PHI', 'reference', '=PHI(Inputs!A6)')
    ,@('PHI', 'reference', '=PHI(Inputs!A7)')
    ,@('PHI', 'reference', '=PHI(Inputs!A8)')
    ,@('PHI', 'reference', '=PHI(Inputs!A13)')

    ,@('GAUSS', 'typical', '=GAUSS(0)')
    ,@('GAUSS', 'typical', '=GAUSS(0.5)')
    ,@('GAUSS', 'typical', '=GAUSS(-0.5)')
    ,@('GAUSS', 'typical', '=GAUSS(1)')
    ,@('GAUSS', 'typical', '=GAUSS(2)')
    ,@('GAUSS', 'cancellation', '=GAUSS(1E-20)')
    ,@('GAUSS', 'cancellation', '=GAUSS(-1E-20)')
    ,@('GAUSS', 'cancellation', '=GAUSS(1E-15)')
    ,@('GAUSS', 'cancellation', '=GAUSS(-1E-15)')
    ,@('GAUSS', 'cancellation', '=GAUSS(1E-8)')
    ,@('GAUSS', 'tail', '=GAUSS(8)')
    ,@('GAUSS', 'tail', '=GAUSS(-8)')
    ,@('GAUSS', 'tail', '=GAUSS(9)')
    ,@('GAUSS', 'tail', '=GAUSS(38)')
    ,@('GAUSS', 'tail', '=GAUSS(-38)')
    ,@('GAUSS', 'tail', '=GAUSS(40)')
    ,@('GAUSS', 'tail', '=GAUSS(-40)')
    ,@('GAUSS', 'tail', '=GAUSS(1E150)')
    ,@('GAUSS', 'tail', '=GAUSS(-1E150)')
    ,@('GAUSS', 'error literal', '=GAUSS(#DIV/0!)')
    ,@('GAUSS', 'error literal', '=GAUSS(#VALUE!)')
    ,@('GAUSS', 'precedence', '=GAUSS(-2^2)')
    ,@('GAUSS', 'text literal', '=GAUSS("1")')
    ,@('GAUSS', 'text literal', '=GAUSS("abc")')
    ,@('GAUSS', 'boolean literal', '=GAUSS(TRUE)')
    ,@('GAUSS', 'boolean literal', '=GAUSS(FALSE)')
    ,@('GAUSS', 'reference', '=GAUSS(Inputs!A2)')
    ,@('GAUSS', 'reference', '=GAUSS(Inputs!A3)')
    ,@('GAUSS', 'reference', '=GAUSS(Inputs!A5)')
    ,@('GAUSS', 'reference', '=GAUSS(Inputs!A6)')
    ,@('GAUSS', 'reference', '=GAUSS(Inputs!A7)')
    ,@('GAUSS', 'reference', '=GAUSS(Inputs!A9)')
    ,@('GAUSS', 'reference', '=GAUSS(Inputs!A13)')

    ,@('STANDARDIZE', 'typical', '=STANDARDIZE(42,40,1.5)')
    ,@('STANDARDIZE', 'typical', '=STANDARDIZE(-3,2,2)')
    ,@('STANDARDIZE', 'typical', '=STANDARDIZE(0,0,1)')
    ,@('STANDARDIZE', 'typical', '=STANDARDIZE(0,5,2)')
    ,@('STANDARDIZE', 'equal x mean', '=STANDARDIZE(7,7,3)')
    ,@('STANDARDIZE', 'equal x mean', '=STANDARDIZE(-7,-7,1E-300)')
    ,@('STANDARDIZE', 'equal x mean', '=STANDARDIZE(9.99999999999999E307,9.99999999999999E307,1E-308)')
    ,@('STANDARDIZE', 'equal x mean', '=STANDARDIZE(9.99999999999999E307,9.99999999999999E307,1E-300)')
    ,@('STANDARDIZE', 'domain', '=STANDARDIZE(1,0,0)')
    ,@('STANDARDIZE', 'domain', '=STANDARDIZE(1,0,-1)')
    ,@('STANDARDIZE', 'domain', '=STANDARDIZE(1,1,0)')
    ,@('STANDARDIZE', 'domain', '=STANDARDIZE(1,0,1E-308)')
    ,@('STANDARDIZE', 'overflow', '=STANDARDIZE(9.99999999999999E307,-9.99999999999999E307,1)')
    ,@('STANDARDIZE', 'overflow', '=STANDARDIZE(9.99999999999999E307,0,0.1)')
    ,@('STANDARDIZE', 'overflow', '=STANDARDIZE(1E200,0,1E-200)')
    ,@('STANDARDIZE', 'overflow', '=STANDARDIZE(9.99999999999999E307,-9.99999999999999E307,9.99999999999999E307)')
    ,@('STANDARDIZE', 'underflow', '=STANDARDIZE(1E-300,0,1E300)')
    ,@('STANDARDIZE', 'underflow', '=STANDARDIZE(1E-307,0,10)')
    ,@('STANDARDIZE', 'underflow', '=STANDARDIZE(2^-1074,0,1)')
    ,@('STANDARDIZE', 'cancellation', '=STANDARDIZE(1+2^-52,1,2^-52)')
    ,@('STANDARDIZE', 'cancellation', '=STANDARDIZE(0.3,0.1+0.2,1)')
    ,@('STANDARDIZE', 'cancellation', '=STANDARDIZE(0.1+0.2,0.3,1E-17)')
    ,@('STANDARDIZE', 'error literal', '=STANDARDIZE(#N/A,#DIV/0!,1)')
    ,@('STANDARDIZE', 'error literal', '=STANDARDIZE(#DIV/0!,#N/A,1)')
    ,@('STANDARDIZE', 'error literal', '=STANDARDIZE(1,#REF!,#N/A)')
    ,@('STANDARDIZE', 'error literal', '=STANDARDIZE(1,2,#NUM!)')
    ,@('STANDARDIZE', 'error precedence', '=STANDARDIZE("abc",#N/A,1)')
    ,@('STANDARDIZE', 'error precedence', '=STANDARDIZE(#N/A,"abc",1)')
    ,@('STANDARDIZE', 'error precedence', '=STANDARDIZE("abc",1,0)')
    ,@('STANDARDIZE', 'error precedence', '=STANDARDIZE(1,"abc",0)')
    ,@('STANDARDIZE', 'error precedence', '=STANDARDIZE(1,2,"abc")')
    ,@('STANDARDIZE', 'error precedence', '=STANDARDIZE(#NAME?,1,-1)')
    ,@('STANDARDIZE', 'error precedence', '=STANDARDIZE(1,1,#NULL!)')
    ,@('STANDARDIZE', 'precedence', '=STANDARDIZE(-2^2,0,2)')
    ,@('STANDARDIZE', 'omitted argument', '=STANDARDIZE(1,,1)')
    ,@('STANDARDIZE', 'text literal', '=STANDARDIZE("1","0","2")')
    ,@('STANDARDIZE', 'text literal', '=STANDARDIZE("","0","1")')
    ,@('STANDARDIZE', 'boolean literal', '=STANDARDIZE(TRUE,FALSE,TRUE)')
    ,@('STANDARDIZE', 'boolean literal', '=STANDARDIZE(1,1,FALSE)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A1,Inputs!A10,Inputs!A12)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A2,0,1)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A3,0,1)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A4,Inputs!A5,Inputs!A4)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A6,0,1)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(1,0,Inputs!A6)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A7,0,1)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A8,Inputs!A9,1)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A11,Inputs!A11,Inputs!A1)')
    ,@('STANDARDIZE', 'reference', '=STANDARDIZE(Inputs!A13,0,2)')
)

function Release-ComObject($Object) {
    if ($null -ne $Object) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
    }
}

function ConvertTo-ValueRecord($Value) {
    if ($null -eq $Value) { return [ordered]@{ type = 'null' } }
    $record = [ordered]@{ type = $Value.GetType().FullName }
    if ($Value -is [double]) {
        $record.invariant = $Value.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
    } elseif ($Value -is [int]) {
        $record.invariant = $Value.ToString([Globalization.CultureInfo]::InvariantCulture)
    } else {
        $record.invariant = [string] $Value
    }
    $record
}

Add-Type -Name ExcelProcess -Namespace Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out uint processId);
'@
$existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$workbooks = $null
$workbook = $null
$sheets = $null
$caseSheet = $null
$inputSheet = $null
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
        decimalSeparator = [string] $excel.International(3) # xlDecimalSeparator
        thousandsSeparator = [string] $excel.International(4) # xlThousandsSeparator
        useSystemSeparators = [bool] $excel.UseSystemSeparators
        calculationMode = 'manual'
        calculateBeforeSave = $false
        file = 'stat-transforms.xlsx'
        inputs = [ordered]@{}
        cases = @()
    }
    New-Item -ItemType Directory -Path $directory | Out-Null

    $workbook = $workbooks.Add(-4167) # xlWBATWorksheet
    $excel.Calculation = -4135 # xlCalculationManual
    $excel.CalculateBeforeSave = $false
    $workbook.RemovePersonalInformation = $true
    $sheets = $workbook.Worksheets
    $caseSheet = $sheets.Item(1)
    $caseSheet.Name = 'Cases'
    $inputSheet = $sheets.Add([Type]::Missing, $caseSheet, 1, -4167)
    $inputSheet.Name = 'Inputs'

    foreach ($address in $inputs.Keys) {
        $spec = $inputs[$address]
        $cell = $inputSheet.Range($address)
        try {
            if ($spec.ContainsKey('formula')) {
                $cell.Formula2 = $spec.formula
            } elseif ($spec.ContainsKey('text')) {
                $cell.NumberFormat = '@'
                $cell.Value2 = $spec.text
            } elseif ($spec.ContainsKey('value')) {
                $cell.Value2 = [double] $spec.value
            }
        } finally {
            Release-ComObject $cell
        }
    }

    $headers = 'Id', 'Function', 'Category', 'Result'
    for ($column = 1; $column -le $headers.Count; $column++) {
        $cell = $caseSheet.Cells.Item(1, $column)
        try { $cell.Value2 = $headers[$column - 1] } finally { Release-ComObject $cell }
    }
    $row = 2
    foreach ($case in $cases) {
        $id = '{0}-{1:000}' -f $case[0], ($row - 1)
        foreach ($pair in @(@(1, $id), @(2, $case[0]), @(3, $case[1]))) {
            $cell = $caseSheet.Cells.Item($row, $pair[0])
            try { $cell.Value2 = $pair[1] } finally { Release-ComObject $cell }
        }
        $cell = $caseSheet.Cells.Item($row, 4)
        try {
            try {
                $cell.Formula2 = $case[2]
            } catch {
                throw "Excel rejected $id $($case[2]): $($_.Exception.Message)"
            }
        } finally {
            Release-ComObject $cell
        }
        $row++
    }

    if ($workbooks.Count -ne 1 -or $excel.Calculation -ne -4135 -or $excel.CalculateBeforeSave) {
        throw 'The calculation environment changed.'
    }
    $excel.CalculateFullRebuild()
    if ($excel.CalculationState -ne 0) {
        throw 'Excel did not report xlDone after CalculateFullRebuild.'
    }

    foreach ($address in $inputs.Keys) {
        $cell = $inputSheet.Range($address)
        try {
            $entry = [ordered]@{ kind = $inputs[$address].kind }
            $entry.formula2 = if ($cell.HasFormula) { [string] $cell.Formula2 } else { $null }
            $entry.value2 = ConvertTo-ValueRecord $cell.Value2
            $record.inputs["Inputs!$address"] = $entry
        } finally {
            Release-ComObject $cell
        }
    }
    $row = 2
    foreach ($case in $cases) {
        $cell = $caseSheet.Cells.Item($row, 4)
        try {
            $record.cases += [ordered]@{
                id = '{0}-{1:000}' -f $case[0], ($row - 1)
                cell = "Cases!D$row"
                function = $case[0]
                category = $case[1]
                formula2Written = $case[2]
                formula2 = [string] $cell.Formula2
                formula = [string] $cell.Formula
                value2 = ConvertTo-ValueRecord $cell.Value2
                text = [string] $cell.Text
            }
        } finally {
            Release-ComObject $cell
        }
        $row++
    }

    $target = Join-Path $directory $record.file
    $workbook.SaveAs($target, 51) # xlOpenXMLWorkbook
    $workbook.Close($false)
    $record.sha256 = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash.ToLowerInvariant()
    $record.bytes = (Get-Item -LiteralPath $target).Length
    $record | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $directory 'capture.json') -Encoding utf8
} finally {
    try {
        if ($ownsExcel) { $excel.Quit() }
    } finally {
        foreach ($owned in $inputSheet, $caseSheet, $sheets, $workbook, $workbooks, $excel) {
            Release-ComObject $owned
        }
    }
}
