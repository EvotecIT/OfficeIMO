@'
Sku,Name,Price,Stock,Checked,Active
1001,Notebook A5,3.20,240,2026-10-02,true
1002,Gel pen blue,1.15,900,2026-10-02,true
1003,Desk lamp,34.90,18,2026-09-28,true
1004,Paper tray,12.50,0,2026-09-28,false
1005,Monitor arm,79.00,12,2026-10-05,true
'@ | Set-Content -Path .\products.csv

New-OfficeAccess -Path .\products.accdb -Title 'Products' {
    $products = Add-OfficeAccessTable -Name Products -PassThru
    $products | Add-OfficeAccessColumn -Name Sku -Type Int32 -PrimaryKey
    $products | Add-OfficeAccessColumn -Name Name -MaxLength 80
    $products | Add-OfficeAccessColumn -Name Price -Type Currency
    $products | Add-OfficeAccessColumn -Name Stock -Type Int32
    $products | Add-OfficeAccessColumn -Name Checked -Type DateTime
    $products | Add-OfficeAccessColumn -Name Active -Type Boolean

    Import-Csv -Path .\products.csv | ForEach-Object {
        @{
            Sku     = [int] $_.Sku
            Name    = $_.Name
            Price   = [decimal] $_.Price
            Stock   = [int] $_.Stock
            Checked = [datetime] $_.Checked
            Active  = $_.Active -eq 'true'
        }
    } | Add-OfficeAccessRow -Table $products
}

# Read the table back and list it in Excel.
Open-OfficeAccess -Path .\products.accdb {
    Get-OfficeAccessRow -TableName Products |
        Export-OfficeExcel -Path .\products.xlsx -Sheet Products -TableStyle TableStyleMedium2 -ColumnFormat @{ Price = '#,##0.00'; Checked = 'yyyy-mm-dd' }
}
