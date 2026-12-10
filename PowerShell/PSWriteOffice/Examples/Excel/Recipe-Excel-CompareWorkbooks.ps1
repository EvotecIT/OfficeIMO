$baseline = '.\Excel-Baseline.xlsx'
$candidate = '.\Excel-Candidate.xlsx'

New-OfficeExcel -Path $baseline {
    ExcelSheet 'Data' {
        Set-OfficeExcelCell -Address A1 -Value 'Status'
        Set-OfficeExcelCell -Address A2 -Value 'Draft'
    }
}

New-OfficeExcel -Path $candidate {
    ExcelSheet 'Data' {
        Set-OfficeExcelCell -Address A1 -Value 'Status'
        Set-OfficeExcelCell -Address A2 -Value 'Ready'
    }
}

Compare-OfficeDocument -ReferencePath $baseline -DifferencePath $candidate
