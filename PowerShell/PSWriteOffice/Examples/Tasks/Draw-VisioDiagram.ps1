New-OfficeVisio -Path .\Network.vsdx {
    Add-OfficeVisioPage -Name 'Overview' {
        Add-OfficeVisioRectangle -Name 'Web' -Text 'Web' -X 2 -Y 4 -Width 2 -Height 1
        Add-OfficeVisioRectangle -Name 'Database' -Text 'Database' -X 6 -Y 4 -Width 2 -Height 1
        Add-OfficeVisioConnector -From 'Web' -To 'Database' -Label 'SQL'
    }
}
