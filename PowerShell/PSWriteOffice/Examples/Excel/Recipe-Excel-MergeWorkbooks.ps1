$target = '.\Excel-Consolidated.xlsx'
$source = '.\Excel-Regional-Source.xlsx'

New-OfficeExcel -Path $target {
    ExcelSheet 'Summary' {
        Set-OfficeExcelCell -Address A1 -Value 'Consolidated service report'
    }
}

New-OfficeExcel -Path $source {
    ExcelSheet 'North' {
        Set-OfficeExcelCell -Address A1 -Value 'North region'
        Set-OfficeExcelCell -Address B1 -Value 42
    }
    ExcelSheet 'South' {
        Set-OfficeExcelCell -Address A1 -Value 'South region'
        Set-OfficeExcelCell -Address B1 -Value 37
    }
}

Copy-OfficeExcelSheet `
    -Path $target `
    -Source $source `
    -Sheet 'North', 'South' `
    -NamePrefix 'Region '
