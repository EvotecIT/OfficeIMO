New-OfficeExcel -Path .\named-range-pricing.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Quote' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Quote Q-1184, workshop laptops' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Prices in EUR, excluding tax. Change a blue cell and the totals follow.'
        Set-OfficeExcelRow 4 'Line', 'Value', 'Formula' -Bold -BackgroundColor '#DBE4FF' -FirstColumn A -LastColumn C

        # Inputs come first, then results that read like the sentence describing them.
        $lines = @(
            @{ Label = 'Quantity';        Name = 'Quantity';       Value = 24;   Format = '#,##0' }
            @{ Label = 'Unit price';      Name = 'UnitPrice';      Value = 1250; Format = '#,##0.00' }
            @{ Label = 'Discount rate';   Name = 'DiscountRate';   Value = 0.1;  Format = '0%' }
            @{ Label = 'Gross total';     Name = 'GrossTotal';     Formula = 'Quantity*UnitPrice';        Format = '#,##0.00' }
            @{ Label = 'Discount amount'; Name = 'DiscountAmount'; Formula = 'GrossTotal*DiscountRate';   Format = '#,##0.00' }
            @{ Label = 'Net total';       Name = 'NetTotal';       Formula = 'GrossTotal-DiscountAmount'; Format = '#,##0.00' }
        )
        $row = 5
        foreach ($line in $lines) {
            Set-OfficeExcelNamedRange -Name $line.Name -Range "B$row" -Global
            Set-OfficeExcelCell "A$row" $line.Label
            if ($line.Formula) {
                Set-OfficeExcelCell "B$row" -Formula $line.Formula -NumberFormat $line.Format
                Set-OfficeExcelCell "C$row" ('=' + $line.Formula)
            } else {
                Set-OfficeExcelCell "B$row" $line.Value -NumberFormat $line.Format -BackgroundColor '#EEF2FF'
            }
            $row++
        }
        Set-OfficeExcelRow 10 -Bold

        Set-OfficeExcelColumn A -Width 24
        Set-OfficeExcelColumn B -Width 18 -Alignment Right
        Set-OfficeExcelColumn C -Width 34
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
