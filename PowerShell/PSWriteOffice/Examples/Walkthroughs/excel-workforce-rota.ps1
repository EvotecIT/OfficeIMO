$rota = @(
    [pscustomobject]@{ 'Team member' = 'Maya';  Mon = 'D'; Tue = 'D'; Wed = 'R'; Thu = '-'; Fri = 'R'; 'Desk days' = 0 }
    [pscustomobject]@{ 'Team member' = 'Leon';  Mon = 'R'; Tue = '-'; Wed = 'D'; Thu = 'D'; Fri = 'R'; 'Desk days' = 0 }
    [pscustomobject]@{ 'Team member' = 'Sofia'; Mon = 'D'; Tue = 'R'; Wed = '-'; Thu = 'R'; Fri = 'D'; 'Desk days' = 0 }
    [pscustomobject]@{ 'Team member' = 'Amir';  Mon = '-'; Tue = 'D'; Wed = 'R'; Thu = 'D'; Fri = 'D'; 'Desk days' = 0 }
)

New-OfficeExcel -Path .\workforce-rota.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Rota' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Weekly support rota' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Week of 21 September 2026. D is desk, R is remote, a dash is a day off.'

        ExcelTable $rota -Address A4 -Name Rota -TableStyle TableStyleMedium2 -NoAutoFilter -CalculatedColumn @{
            'Desk days' = 'COUNTIF(Rota[@[Mon]:[Fri]],"D")'
        }
        ExcelValidation B5:F8 -Type List -Values D, R, '-' -NoBlank
        ExcelConditionalFormat -Range B5:F8 -Rule ContainsText -Text D -BackgroundColor '#DCFCE7'
        ExcelConditionalFormat -Range B5:F8 -Rule ContainsText -Text R -BackgroundColor '#DBEAFE'
        Set-OfficeExcelCell A10 'On the desk'
        foreach ($day in 'B', 'C', 'D', 'E', 'F') {
            Set-OfficeExcelCell "${day}10" -Formula "COUNTIF(${day}5:${day}8,`"D`")"
        }
        Set-OfficeExcelRow 10 -Bold
        Set-OfficeExcelColumn A -Width 18
        Set-OfficeExcelColumn B -Width 9 -Alignment Center
        Set-OfficeExcelColumn C -Width 9 -Alignment Center
        Set-OfficeExcelColumn D -Width 9 -Alignment Center
        Set-OfficeExcelColumn E -Width 9 -Alignment Center
        Set-OfficeExcelColumn F -Width 9 -Alignment Center
        Set-OfficeExcelColumn G -Width 13 -Alignment Center
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
