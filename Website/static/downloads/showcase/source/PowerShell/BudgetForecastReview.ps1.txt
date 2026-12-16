<#
.SYNOPSIS
Creates an editable forecast workbook and a management review from the same CSV.
.DESCRIPTION
The checked-in CSV is synthetic annual spending in USD. Positive forecast variance means
overspend. Workbook formulas retain the calculation; the Word/PDF review records the same
input snapshot. Regenerate the review after editing the workbook or changing the CSV.
.EXAMPLE
pwsh -NoProfile -File ./BudgetForecastReview.ps1 -InputPath ./BudgetForecast.csv -OutputDirectory ./out
.EXAMPLE
./BudgetForecastReview.ps1 -InputPath ./Finance.csv -AsOfDate 2026-09-30 -OutputDirectory ./out
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [string] $InputPath = '',
    [datetime] $AsOfDate = '2026-09-30',
    [string] $ModuleVersion
)

$ErrorActionPreference = 'Stop'
$usingSampleInput = -not $InputPath
if (-not $InputPath) { $InputPath = Join-Path $PSScriptRoot 'Data/BudgetForecast.csv' }
$inputLabel = if ($usingSampleInput) { 'Synthetic USD sample' } else { 'USD forecast snapshot' }
if ($ModuleVersion) {
    Import-Module PSWriteOffice -RequiredVersion $ModuleVersion -ErrorAction Stop
} else {
    Import-Module PSWriteOffice -ErrorAction Stop
}
$culture = [Globalization.CultureInfo]::InvariantCulture
$money = [Globalization.CultureInfo]::GetCultureInfo('en-US')
$inputRows = @(Import-Csv -LiteralPath $InputPath -Encoding UTF8)
if (-not $inputRows.Count) { throw 'Provide at least one department in the budget CSV.' }
$rows = @(foreach ($item in $inputRows) {
    foreach ($field in 'Department','Owner','Budget','Actual','Forecast','Action') {
        if ($field -notin $item.PSObject.Properties.Name -or [string]::IsNullOrWhiteSpace($item.$field)) {
            throw "Every budget row needs a value for $field."
        }
    }
    $amounts = @{}
    foreach ($field in 'Budget','Actual','Forecast') {
        $amountText = ([string]$item.$field).Trim()
        if ($amountText -cnotmatch '^[0-9]+(?:\.[0-9]{1,2})?$') {
            throw "$field must be non-negative USD with at most two decimal places and no group separators for $($item.Department)."
        }
        $value = [decimal]::Parse($amountText, [Globalization.NumberStyles]::AllowDecimalPoint, $culture)
        $amounts[$field] = $value
    }
    [pscustomobject]@{ Department=$item.Department; Owner=$item.Owner; Budget=$amounts.Budget; Actual=$amounts.Actual;
        Forecast=$amounts.Forecast; Variance=$amounts.Forecast-$amounts.Budget; Action=$item.Action }
})
[decimal]$totalBudget = 0
[decimal]$totalActual = 0
[decimal]$totalForecast = 0
foreach ($item in $rows) { $totalBudget += $item.Budget; $totalActual += $item.Actual; $totalForecast += $item.Forecast }
$variance = $totalForecast - $totalBudget
$exceptions = @($rows | Where-Object Variance -gt 0 | Sort-Object Variance -Descending)
$lastRow = $rows.Count + 1
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$xlsx = Join-Path $OutputDirectory 'BudgetForecastReview.xlsx'
$docx = Join-Path $OutputDirectory 'BudgetForecastReview.docx'
$pdf = Join-Path $OutputDirectory 'BudgetForecastReview.pdf'

#region Excerpt:pswriteoffice-budget-review
New-OfficeExcel -Path $xlsx -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Review' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelColumn -Column A -Width 44
        Set-OfficeExcelColumn -Column B -Width 24
        Set-OfficeExcelCell -Address A1 -Value 'Annual forecast review'
        Set-OfficeExcelRow -Row 1 -Bold $true -Height 32
        Set-OfficeExcelCell -Address A2 -Value "Snapshot: $($AsOfDate.ToString('yyyy-MM-dd')) | USD"
        Set-OfficeExcelCell -Address A3 -Value 'Approved budget'
        Set-OfficeExcelCell -Address B3 -Formula "SUM(Detail!C2:C$lastRow)" -NumberFormat '$#,##0.00'
        Set-OfficeExcelCell -Address A4 -Value 'Actual spend'
        Set-OfficeExcelCell -Address B4 -Formula "SUM(Detail!D2:D$lastRow)" -NumberFormat '$#,##0.00'
        Set-OfficeExcelCell -Address A5 -Value 'Year-end forecast'
        Set-OfficeExcelCell -Address B5 -Formula "SUM(Detail!E2:E$lastRow)" -NumberFormat '$#,##0.00'
        Set-OfficeExcelCell -Address A6 -Value 'Forecast above / below budget'
        Set-OfficeExcelCell -Address B6 -Formula 'B5-B3' -NumberFormat '[Red]$#,##0.00;[Green]-$#,##0.00;$0.00'
        Set-OfficeExcelRow -Row 6 -Bold $true -BackgroundColor '#EFF6FF' -FirstColumn 1 -LastColumn 2
        Set-OfficeExcelCell -Address A8 -Value 'Positive variance is overspend. Review each exception with its owner.'
        Set-OfficeExcelRow -Row 8 -WrapText $true -Height 34
        Set-OfficeExcelPageSetup -Orientation Landscape -FitToWidth 1 -FitToHeight 0 -PrintArea 'A1:B8'
    }
    ExcelSheet 'Detail' {
        ExcelTable -InputObject $rows -Name 'BudgetForecast' -Style TableStyleMedium4
        Set-OfficeExcelSheetView -FreezeRows 1
        Set-OfficeExcelColumn -Column A -Width 36
        Set-OfficeExcelColumn -Column B -Width 24
        foreach ($column in 'C','D','E','F') { Set-OfficeExcelColumn -Column $column -Width 20 }
        Set-OfficeExcelColumn -Column G -Width 62
        foreach ($header in 'Budget','Actual','Forecast','Variance') { Set-OfficeExcelColumn -Header $header -NumberFormat '$#,##0.00' }
        for ($row = 2; $row -le $lastRow; $row++) {
            Set-OfficeExcelCell -Address "F$row" -Formula "E$row-C$row" -NumberFormat '[Red]$#,##0.00;[Green]-$#,##0.00;$0.00'
            Set-OfficeExcelRow -Row $row -WrapText $true
        }
        ExcelValidation -Type Decimal -Range "C2:E$lastRow" -Operator GreaterThanOrEqual -Value 0 -NoBlank -ErrorTitle 'Non-negative USD amount' -ErrorMessage 'Enter zero or a positive amount.'
        Set-OfficeExcelPageSetup -Orientation Landscape -FitToWidth 1 -FitToHeight 0 -RepeatRows '1:1' -PrintArea "A1:G$lastRow"
    }
}

$reviewRows = $rows | Select-Object Department,
    @{Name='Budget (USD)';Expression={$_.Budget.ToString('N2',$money)}},
    @{Name='Forecast (USD)';Expression={$_.Forecast.ToString('N2',$money)}},
    @{Name='Variance (USD)';Expression={$_.Variance.ToString('+#,##0.00;-#,##0.00;0.00',$money)}}
New-OfficeWord -Path $docx {
    WordHeader { WordParagraph -Text "FINANCE | $inputLabel | $($AsOfDate.ToString('yyyy-MM-dd'))" }
    WordFooter { WordPageNumber -IncludeTotal }
    WordParagraph { Set-OfficeWordParagraph -SpacingAfter 12 -KeepWithNext:$true; WordText 'Budget and forecast review' -Bold -Size 25 -Color '17365D' }
    WordParagraph -Text "Forecast $($totalForecast.ToString('C2',$money)) against budget $($totalBudget.ToString('C2',$money)); actual spend $($totalActual.ToString('C2',$money))."
    WordParagraph -Text "$(if ($variance -eq 0) {'The forecast matches the approved budget.'} else { "The forecast is $([math]::Abs($variance).ToString('C2',$money)) $(if ($variance -gt 0) {'above'} else {'below'}) budget." }) $($exceptions.Count) department(s) need an overspend decision."
    WordParagraph -Text 'Positive variance is overspend; negative is favorable. The workbook retains detail, formulas and input validation. Regenerate this dated review after changing the CSV.'
    WordParagraph -Style Heading1 { WordText 'Owner decisions'; Set-OfficeWordParagraph -KeepWithNext:$true -SpacingBefore 12 -SpacingAfter 6 }
    WordList -Style Bulleted {
        foreach ($item in $exceptions) {
            $decision = WordListItem -Text "$($item.Department) | $($item.Owner): $($item.Action). Forecast overspend $($item.Variance.ToString('C2',$money))." -PassThru
            Set-OfficeWordParagraph -Paragraph $decision -KeepLinesTogether:$true
        }
        if (-not $exceptions.Count) { WordListItem -Text 'No overspend exceptions. Confirm the remaining forecast assumptions with department owners.' }
    }
    WordParagraph -Style Heading1 { WordText 'Department view'; Set-OfficeWordParagraph -KeepWithNext:$true -SpacingBefore 12 -SpacingAfter 6 }
    $table = WordTable -InputObject $reviewRows -Style GridTable4Accent1 -Layout AutoFitToWindow -PassThru
    $table.RepeatHeaderRow = $true
    foreach ($tableRow in $table.Rows) { $tableRow.AllowRowBreakAcrossPages = $false }
    $table | Get-OfficeWordTableCell | ForEach-Object {
        $_.PaddingTop = [OfficeIMO.OfficeLength]::Centimeters(0.12); $_.PaddingBottom = [OfficeIMO.OfficeLength]::Centimeters(0.12)
        $_.PaddingLeft = [OfficeIMO.OfficeLength]::Centimeters(0.16); $_.PaddingRight = [OfficeIMO.OfficeLength]::Centimeters(0.16)
    }

}
Convert-OfficeDocument -LiteralPath $docx -OutputPath $pdf -Route docx-pdf
#endregion
Get-Item -LiteralPath $xlsx,$docx,$pdf | Select-Object Name,Length
