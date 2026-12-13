$delivery = @(
    [pscustomobject]@{ Workstream = 'Discovery'; Planned = 12; Used = 12; Remaining = 0 }
    [pscustomobject]@{ Workstream = 'Build';     Planned = 30; Used = 18; Remaining = 0 }
    [pscustomobject]@{ Workstream = 'Pilot';     Planned = 10; Used = 3;  Remaining = 0 }
    [pscustomobject]@{ Workstream = 'Handover';  Planned = 8;  Used = 0;  Remaining = 0 }
)

New-OfficeExcel -Path .\project-workbook.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Delivery' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Customer portal, weekly delivery' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Days planned and used by workstream. The Summary sheet reads this table.'

        ExcelTable $delivery -Address A4 -Name Delivery -TableStyle TableStyleMedium2 -NoAutoFilter -CalculatedColumn @{
            Remaining = '[@Planned]-[@Used]'
        }
        Set-OfficeExcelColumn A -Width 22
        foreach ($column in 'B', 'C', 'D') { Set-OfficeExcelColumn $column -Width 15 -Alignment Right }
        ExcelChart -Range A4:C8 -Type BarClustered -Address A11 -Title 'Planned and used days' -Width 540px -Height 260px
    }

    ExcelSheet 'Summary' {
        Set-OfficeExcelCell A1 'Planned days'
        Set-OfficeExcelCell B1 -Formula 'SUM(Delivery[Planned])'
        Set-OfficeExcelCell A2 'Used days'
        Set-OfficeExcelCell B2 -Formula 'SUM(Delivery[Used])'
        Set-OfficeExcelCell A3 'Progress'
        Set-OfficeExcelCell B3 -Formula 'B2/B1' -NumberFormat '0%'
        Set-OfficeExcelRow 3 -Bold
        Set-OfficeExcelColumn A -Width 18
    }
}
