[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $OutputPath
)

$ErrorActionPreference = 'Stop'
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ([IO.Path]::GetExtension($output) -ne '.xlsx' -or
    (Test-Path -LiteralPath $output) -or
    !(Test-Path -LiteralPath (Split-Path -Parent $output) -PathType Container)) {
    throw 'Choose a new .xlsx path inside an existing directory.'
}
$cases = Import-Csv -LiteralPath (Join-Path $PSScriptRoot 'cases.tsv') -Delimiter ([char]9)

Add-Type -Namespace ExcelEvidence -Name NativeWindow -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out uint pid);
"@

$existingProcesses = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$application = $null
$book = $null
$ownsProcess = $false
try {
    $application = New-Object -ComObject Excel.Application
    [uint32] $excelProcessId = 0
    [void] [ExcelEvidence.NativeWindow]::GetWindowThreadProcessId(
        [IntPtr][int]$application.Hwnd, [ref]$excelProcessId)
    $ownsProcess = $excelProcessId -gt 0 -and $excelProcessId -notin $existingProcesses
    if (!$ownsProcess) { throw 'Excel did not start a dedicated process.' }

    $application.Visible = $false
    $application.DisplayAlerts = $false
    $application.AutomationSecurity = 3
    $application.UseSystemSeparators = $false
    $application.DecimalSeparator = '.'
    $application.ThousandsSeparator = ','

    $book = $application.Workbooks.Add(-4167)  # xlWBATWorksheet
    $book.RemovePersonalInformation = $true
    $lastSheet = $null
    foreach ($group in ($cases | Group-Object sheet)) {
        if ($null -eq $lastSheet) {
            $sheet = $book.Worksheets.Item(1)
        } else {
            $sheet = $book.Worksheets.Add([Type]::Missing, $lastSheet)
        }
        try {
            $sheet.Name = $group.Name
            $sheet.Range('A:A').NumberFormat = '@'
            $sheet.Range('A1').Value2 = 'Case'
            $sheet.Range('B1').Value2 = if ($group.Name -eq 'Inputs') { 'Input' } else { 'Result' }
            $sheet.Range('A1:B1').Font.Bold = $true
            $sheet.Range('A:A').ColumnWidth = 49
            $sheet.Range('B:B').ColumnWidth = 25

            $row = 2
            foreach ($case in $group.Group) {
                $sheet.Range("A$row").Value2 = $case.case
                $cell = $sheet.Range("B$row")
                try {
                    switch -Regex ($case.kind) {
                        'formula' {
                            $cell.Formula2 = $case.entry
                            if ($cell.HasFormula -ne $true) {
                                throw 'Formula2 did not register a formula.'
                            }
                        }
                        '^(number|boolean)$' { $cell.Formula2 = $case.entry }
                        'text' {
                            $cell.NumberFormat = '@'
                            $cell.Value2 = $case.entry
                            if ($cell.Value2 -cne $case.entry) { throw 'Excel changed the text input.' }
                        }
                        'blank' { }
                        default { throw "Unknown case kind $($case.kind)." }
                    }
                } catch {
                    throw "$($group.Name)!B$row ($($case.case)) failed. $($_.Exception.Message)"
                } finally {
                    [void] [Runtime.InteropServices.Marshal]::ReleaseComObject($cell)
                }
                $row++
            }
        } finally {
            if ($null -ne $lastSheet) {
                [void] [Runtime.InteropServices.Marshal]::ReleaseComObject($lastSheet)
            }
            $lastSheet = $sheet
        }
    }

    $firstCaseSheet = $book.Worksheets.Item('DOLLARDE')
    $firstCaseSheet.Activate()
    [void] [Runtime.InteropServices.Marshal]::ReleaseComObject($firstCaseSheet)
    [void] [Runtime.InteropServices.Marshal]::ReleaseComObject($lastSheet)

    $application.CalculateFullRebuild()
    if ($application.CalculationState -ne 0) { throw 'Excel did not finish calculating.' }
    $book.SaveAs($output, 51)  # xlOpenXMLWorkbook

    $exe = (Get-Process -Id $excelProcessId).MainModule.FileVersionInfo
    $provenance = [ordered]@{
        excelVersion = [string] $application.Version
        excelBuild = [string] $application.Build
        excelExeVersion = $exe.FileVersion
        excelUiLcid = $application.LanguageSettings.LanguageID(2)
        decimalSeparator = $application.DecimalSeparator
        thousandsSeparator = $application.ThousandsSeparator
        calculatedUtc = [DateTime]::UtcNow.ToString('o')
    }
} finally {
    try {
        if ($null -ne $book) { $book.Close($false) }
    } finally {
        if ($ownsProcess) { $application.Quit() }
        foreach ($comObject in @($book, $application)) {
            if ($null -ne $comObject) {
                [void] [Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObject)
            }
        }
    }
}

$provenance.workbookSha256 = (Get-FileHash -LiteralPath $output -Algorithm SHA256).Hash.ToLowerInvariant()
$provenance | ConvertTo-Json
