$assets = @(
    [pscustomobject]@{ Asset = 'Workshop laptops';     Cost = 7200; Residual = 600; 'Life (years)' = 3; 'Annual charge' = 0; 'Book value, year 1' = 0 }
    [pscustomobject]@{ Asset = 'Meeting-room screens'; Cost = 3600; Residual = 300; 'Life (years)' = 4; 'Annual charge' = 0; 'Book value, year 1' = 0 }
    [pscustomobject]@{ Asset = 'Storage equipment';    Cost = 9200; Residual = 800; 'Life (years)' = 5; 'Annual charge' = 0; 'Book value, year 1' = 0 }
    [pscustomobject]@{ Asset = 'Lab instruments';      Cost = 4800; Residual = 400; 'Life (years)' = 4; 'Annual charge' = 0; 'Book value, year 1' = 0 }
)

New-OfficeExcel -Path .\asset-depreciation.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Assets' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Asset depreciation register' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Straight-line schedule in EUR. Cost above residual value, spread over the useful life.'

        ExcelTable $assets -Address A4 -Name Assets -TableStyle TableStyleMedium2 -ColumnFormat @{
            Cost = '#,##0.00'
            Residual = '#,##0.00'
            'Annual charge' = '#,##0.00'
            'Book value, year 1' = '#,##0.00'
        } -CalculatedColumn @{
            'Annual charge' = '([@Cost]-[@Residual])/[@[Life (years)]]'
            'Book value, year 1' = '[@Cost]-[@[Annual charge]]'
        }
        ExcelValidation D5:D8 -Type WholeNumber -Operator Between -Value 1 -SecondValue 50
        Set-OfficeExcelCell A10 'Total annual charge'
        Set-OfficeExcelCell E10 -Formula 'SUM(Assets[Annual charge])' -NumberFormat '#,##0.00'
        Set-OfficeExcelRow 10 -Bold
        Set-OfficeExcelColumn A -Width 24
        Set-OfficeExcelColumn B -Width 13 -Alignment Right
        Set-OfficeExcelColumn C -Width 13 -Alignment Right
        Set-OfficeExcelColumn D -Width 13 -Alignment Right
        Set-OfficeExcelColumn E -Width 15 -Alignment Right
        Set-OfficeExcelColumn F -Width 20 -Alignment Right
        Set-OfficeExcelPageSetup -Orientation Landscape -FitToWidth 1 -FitToHeight 0
    }
}
