$weeks = @(
    [pscustomobject]@{ Week = 'Week 32'; Received = 82;  Resolved = 79;  'Net change' = 0 }
    [pscustomobject]@{ Week = 'Week 33'; Received = 95;  Resolved = 90;  'Net change' = 0 }
    [pscustomobject]@{ Week = 'Week 34'; Received = 88;  Resolved = 94;  'Net change' = 0 }
    [pscustomobject]@{ Week = 'Week 35'; Received = 105; Resolved = 98;  'Net change' = 0 }
    [pscustomobject]@{ Week = 'Week 36'; Received = 97;  Resolved = 104; 'Net change' = 0 }
    [pscustomobject]@{ Week = 'Week 37'; Received = 91;  Resolved = 100; 'Net change' = 0 }
)

New-OfficeExcel -Path .\operational-trends.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Weekly trend' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Support workload over six weeks' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Requests received and resolved, August and September 2026.'

        ExcelTable $weeks -Address A4 -Name Workload -TableStyle TableStyleMedium2 -CalculatedColumn @{
            'Net change' = '[@Received]-[@Resolved]'
        }
        ExcelChart -Table Workload -Type Line -Address A13 -Title 'Received and resolved requests' `
            -Category Week -Value 'Received', 'Resolved' -Width 500px -Height 280px
        Set-OfficeExcelColumn A -Width 16
        foreach ($column in 'B', 'C', 'D') { Set-OfficeExcelColumn $column -Width 16 -Alignment Right }
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
