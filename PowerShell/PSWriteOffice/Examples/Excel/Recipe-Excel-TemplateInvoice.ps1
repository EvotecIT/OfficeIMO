$template = '.\Invoice-Template.xlsx'
$invoice = '.\Invoice-1042.xlsx'

New-OfficeExcel -Path $template {
    ExcelSheet 'Invoice' {
        Set-OfficeExcelCell -Address A1 -Value 'Invoice {{Number}}'
        Set-OfficeExcelCell -Address A3 -Value 'Customer: {{Customer}}'
        Set-OfficeExcelCell -Address A5 -Value 'Amount: {{Amount:currency}}'
        Set-OfficeExcelCell -Address A7 -Value 'Due: {{Due:date}}'
    }
}

Copy-Item -Path $template -Destination $invoice
Open-OfficeExcel -Path $invoice { Invoke-OfficeExcelTemplate  -Value @{
    Number = '1042'
    Customer = 'Northwind Traders'
    Amount = 1840.50
    Due = [datetime]'2026-09-15'
} }
