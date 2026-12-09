$path = '.\Budget-Dashboard.xlsx'
$budget = @(
    [pscustomobject]@{ Department = 'Engineering'; Budget = 240000; Actual = 218500; Forecast = 236000 }
    [pscustomobject]@{ Department = 'Operations'; Budget = 160000; Actual = 151200; Forecast = 164000 }
    [pscustomobject]@{ Department = 'Sales'; Budget = 190000; Actual = 177800; Forecast = 188500 }
    [pscustomobject]@{ Department = 'Support'; Budget = 110000; Actual = 104300; Forecast = 109000 }
)
$budget = $budget | Select-Object *, @{ Name = 'Variance'; Expression = { $_.Forecast - $_.Budget } }
$forecastVariance = ($budget | Measure-Object -Property Variance -Sum).Sum
$overspend = @($budget | Where-Object Variance -gt 0 | Select-Object -ExpandProperty Department)
$decision = if ($overspend.Count) { 'Decision: review overspend in ' + ($overspend -join ', ') + '.' } else { 'Decision: confirm the forecast remains within budget.' }

New-OfficeExcel -Path $path -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Dashboard' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelColumn -Column A -Width 38
        Set-OfficeExcelColumn -Column B -Width 24
        Set-OfficeExcelCell -Address A1 -Value 'Department budget review'
        Set-OfficeExcelRow -Row 1 -Bold:$true -Height 32
        Set-OfficeExcelCell -Address A2 -Value 'Illustrative annual forecast | USD'
        Set-OfficeExcelCell -Address A3 -Value 'Total budget'
        Set-OfficeExcelCell -Address B3 -Formula 'SUM(Detail!B2:B5)' -NumberFormat '$#,##0'
        Set-OfficeExcelCell -Address A4 -Value 'Actual spend'
        Set-OfficeExcelCell -Address B4 -Formula 'SUM(Detail!C2:C5)' -NumberFormat '$#,##0'
        Set-OfficeExcelCell -Address A5 -Value 'Forecast variance'
        Set-OfficeExcelCell -Address B5 -Formula 'SUM(Detail!E2:E5)' -NumberFormat '[Red]$#,##0;[Green]-$#,##0'
        Set-OfficeExcelRow -Row 5 -Bold:$true -BackgroundColor $(if ($forecastVariance -gt 0) { '#FEE2E2' } else { '#DCFCE7' }) -FirstColumn 1 -LastColumn 2
        Set-OfficeExcelCell -Address A7 -Value 'Negative variance means the forecast is below budget.'
        Set-OfficeExcelRow -Row 7 -WrapText:$true -Height 34
        Set-OfficeExcelCell -Address A9 -Value $decision
        Set-OfficeExcelRow -Row 9 -WrapText:$true -Height 34
        Set-OfficeExcelPageSetup -Orientation Landscape
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
        Set-OfficeExcelPageSetup -PrintArea 'A1:B9'
    }

    ExcelSheet 'Detail' {
        ExcelTable -InputObject $budget -Name 'DepartmentBudget' -Address A1 -TableStyle 'TableStyleMedium4'
        Set-OfficeExcelSheetView -FreezeRows 1
        ExcelConditionalFormat -DataBar -Range 'C2:C5' -Color '#5B9BD5'
        ExcelConditionalFormat -Range 'D2:D5' -IconSet ThreeTrafficLights1
        foreach ($header in 'Budget', 'Actual', 'Forecast', 'Variance') {
            Set-OfficeExcelColumn -Header $header -NumberFormat '$#,##0' -AutoFit
        }
        for ($row = 2; $row -le $budget.Count + 1; $row++) {
            Set-OfficeExcelCell -Address "E$row" -Formula "D$row-B$row" -NumberFormat '[Red]$#,##0;[Green]-$#,##0'
        }
        ExcelChart -Range 'A1:D5' -Address A7 -Type ColumnClustered -Title 'Budget, actual, and forecast' -Width 780px -Height 340px
    }

    ExcelTableOfContents -Name 'Index' -BackLink -BackLinkText 'Back to Index'
}
