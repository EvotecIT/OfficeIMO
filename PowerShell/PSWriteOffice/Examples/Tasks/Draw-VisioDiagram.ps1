New-OfficeVisio -Path .\Network.vsdx {
    Add-OfficeVisioPage -Name 'Overview' {
        Add-OfficeVisioShape -Name 'Web' -Text 'Web' -Left 1in -Top 7.193in -Width 2in -Height 1in
        Add-OfficeVisioShape -Name 'Database' -Text 'Database' -Left 5in -Top 7.193in -Width 2in -Height 1in
        Add-OfficeVisioConnector -From 'Web' -To 'Database' -Label 'SQL'
    }
}
