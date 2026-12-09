New-OfficeExcel -Path .\Order-totals.xlsx {
    Add-OfficeExcelSheet -Name 'Orders' {
        Add-OfficeExcelTable -InputObject @(
            [pscustomobject]@{ Customer = 'Contoso'; Total = 1200 }
            [pscustomobject]@{ Customer = 'Fabrikam'; Total = 860 }
        ) -Name 'Orders'
    }
}

Import-OfficeExcel -Path .\Order-totals.xlsx -Sheet 'Orders' | Where-Object Total -gt 1000
