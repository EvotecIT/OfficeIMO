$assets = @(
    [pscustomobject]@{ 'Asset tag' = 'NW-1042'; Category = 'Laptop';  'Assigned team' = 'Delivery';    Purchased = [datetime]'2026-01-12'; Cost = 1240; Status = 'In use' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1043'; Category = 'Monitor'; 'Assigned team' = 'Support';     Purchased = [datetime]'2026-01-12'; Cost = 320;  Status = 'In use' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1044'; Category = 'Dock';    'Assigned team' = 'Engineering'; Purchased = [datetime]'2026-02-03'; Cost = 185;  Status = 'In stock' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1045'; Category = 'Laptop';  'Assigned team' = 'Operations';  Purchased = [datetime]'2026-02-17'; Cost = 1390; Status = 'In use' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1046'; Category = 'Tablet';  'Assigned team' = 'Delivery';    Purchased = [datetime]'2026-03-02'; Cost = 680;  Status = 'In repair' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1047'; Category = 'Laptop';  'Assigned team' = 'Support';     Purchased = [datetime]'2026-03-09'; Cost = 1240; Status = 'In use' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1048'; Category = 'Monitor'; 'Assigned team' = 'Operations';  Purchased = [datetime]'2026-03-23'; Cost = 320;  Status = 'In stock' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1049'; Category = 'Phone';   'Assigned team' = 'Delivery';    Purchased = [datetime]'2026-04-06'; Cost = 540;  Status = 'In use' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1050'; Category = 'Dock';    'Assigned team' = 'Support';     Purchased = [datetime]'2026-04-06'; Cost = 185;  Status = 'In use' }
    [pscustomobject]@{ 'Asset tag' = 'NW-1051'; Category = 'Laptop';  'Assigned team' = 'Engineering'; Purchased = [datetime]'2026-04-20'; Cost = 1590; Status = 'In stock' }
)

New-OfficeExcel -Path .\object-export.xlsx -Theme Modern {
    ExcelSheet 'Assets' {
        ExcelTable $assets -Name Assets -TableStyle TableStyleMedium2 -ColumnFormat @{ Purchased = 'd mmm yyyy'; Cost = '#,##0.00' }
        foreach ($column in 'A', 'B', 'C', 'D', 'E', 'F') { Set-OfficeExcelColumn $column -Width 17 }
        Set-OfficeExcelSheetView -FreezeRows 1
    }
}
