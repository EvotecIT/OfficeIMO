$training = @(
    [pscustomobject]@{ Colleague = 'Maya Ellis';  'Service basics' = 'Complete';  'Data handling' = 'Complete';    Recovery = 'Complete';    Completed = 0 }
    [pscustomobject]@{ Colleague = 'Leon Brooks'; 'Service basics' = 'Complete';  'Data handling' = 'Scheduled';   Recovery = 'Not started'; Completed = 0 }
    [pscustomobject]@{ Colleague = 'Sofia Chen';  'Service basics' = 'Complete';  'Data handling' = 'Complete';    Recovery = 'Scheduled';   Completed = 0 }
    [pscustomobject]@{ Colleague = 'Amir Patel';  'Service basics' = 'Scheduled'; 'Data handling' = 'Not started'; Recovery = 'Not started'; Completed = 0 }
    [pscustomobject]@{ Colleague = 'Eva Morgan';  'Service basics' = 'Complete';  'Data handling' = 'Complete';    Recovery = 'Complete';    Completed = 0 }
)

New-OfficeExcel -Path .\training-matrix.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Training' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Team training coverage' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Three required modules. Change a status and the counts follow.'

        ExcelTable $training -Address A4 -Name Training -TableStyle TableStyleMedium2 -CalculatedColumn @{
            Completed = 'COUNTIF(Training[@[Service basics]:[Recovery]],"Complete")'
        }
        ExcelValidation B5:D9 -Type List -Values 'Not started', 'Scheduled', 'Complete'
        ExcelConditionalFormat -Range B5:D9 -Rule ContainsText -Text 'Complete' -BackgroundColor '#DCFCE7'
        ExcelConditionalFormat -Range B5:D9 -Rule ContainsText -Text 'Not started' -BackgroundColor '#FEE2E2'
        Set-OfficeExcelCell A11 'Team completion'
        Set-OfficeExcelCell E11 -Formula 'SUM(Training[Completed])/(ROWS(Training[Colleague])*3)' -NumberFormat '0%'
        Set-OfficeExcelRow 11 -Bold
        Set-OfficeExcelColumn A -Width 20
        Set-OfficeExcelColumn B -Width 17
        Set-OfficeExcelColumn C -Width 17
        Set-OfficeExcelColumn D -Width 17
        Set-OfficeExcelColumn E -Width 13 -Alignment Right
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
