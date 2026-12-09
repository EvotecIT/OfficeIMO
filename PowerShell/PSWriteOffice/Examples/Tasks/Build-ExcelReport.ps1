$orders = @(
    [pscustomobject]@{ Customer = 'Contoso'; Region = 'North'; Total = 12400 }
    [pscustomobject]@{ Customer = 'Fabrikam'; Region = 'South'; Total = 8900 }
    [pscustomobject]@{ Customer = 'Northwind'; Region = 'North'; Total = 15100 }
)

New-OfficeExcel -Path .\Orders.xlsx {
    Add-OfficeExcelSheet -Name 'Orders' {
        Add-OfficeExcelTable -InputObject $orders -Name 'Orders'
        Add-OfficeExcelChart -Table 'Orders' -Category Customer -Value Total -Address F2 -Type Column -Title 'Revenue by customer'
    }
}
