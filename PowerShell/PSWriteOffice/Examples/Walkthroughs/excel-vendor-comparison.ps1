$vendors = @(
    [pscustomobject]@{ Vendor = 'Cedar Services';   'Quality (50%)' = 4; 'Delivery (30%)' = 3; 'Support (20%)' = 5; 'Weighted score' = 0 }
    [pscustomobject]@{ Vendor = 'Harbour Systems';  'Quality (50%)' = 3; 'Delivery (30%)' = 5; 'Support (20%)' = 4; 'Weighted score' = 0 }
    [pscustomobject]@{ Vendor = 'Juniper Partners'; 'Quality (50%)' = 5; 'Delivery (30%)' = 4; 'Support (20%)' = 3; 'Weighted score' = 0 }
)

New-OfficeExcel -Path .\vendor-comparison.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Evaluation' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Vendor evaluation scorecard' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Scores run from 1 (limited evidence) to 5 (strong evidence).'

        ExcelTable $vendors -Address A4 -Name VendorScores -TableStyle TableStyleMedium2 -ColumnFormat @{
            'Weighted score' = '0.00'
        } -CalculatedColumn @{
            'Weighted score' = '[@[Quality (50%)]]*0.5+[@[Delivery (30%)]]*0.3+[@[Support (20%)]]*0.2'
        }
        ExcelValidation B5:D7 -Type WholeNumber -Operator Between -Value 1 -SecondValue 5
        ExcelConditionalFormat -Range E5:E7 -Rule Top10 -Rank 1 -BackgroundColor '#DCFCE7'
        Set-OfficeExcelCell A9 'Keep the evidence behind each score with the review record.'
        Set-OfficeExcelColumn A -Width 22
        Set-OfficeExcelColumn B -Width 16 -Alignment Right
        Set-OfficeExcelColumn C -Width 16 -Alignment Right
        Set-OfficeExcelColumn D -Width 16 -Alignment Right
        Set-OfficeExcelColumn E -Width 18 -Alignment Right
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
