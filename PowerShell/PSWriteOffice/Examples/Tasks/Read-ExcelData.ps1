New-OfficeExcel -Path .\Orders.xlsx {
    Add-OfficeExcelSheet -Name 'Orders' {
        Add-OfficeExcelTable -InputObject @(
            [pscustomobject]@{ Customer = 'Contoso'; Total = 1200 }
            [pscustomobject]@{ Customer = 'Fabrikam'; Total = 860 }
        ) -Name 'Orders'
    }
}

Import-OfficeExcel -Path .\Orders.xlsx -Sheet 'Orders' | Where-Object Total -gt 1000
