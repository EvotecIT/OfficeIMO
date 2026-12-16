$path = '.\Service-Flow.vsdx'

New-OfficeVisio -Path $path -Width 10in -Height 6in -Title 'Service request flow' {
    VisioTextBox 'Service request flow' -Left 3in -Top 0.4in -Width 4in -Height 0.4in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'
    VisioShape -Key request -Text 'Request' -Left 1.1in -Top 2.55in -Width 1.8in -Height 0.9in -FillColor '#DBEAFE'
    VisioShape -Key approve -Text 'Approval' -Left 4.1in -Top 2.55in -Width 1.8in -Height 0.9in -FillColor '#FEF3C7'
    VisioShape -Key deliver -Text 'Delivery' -Left 7.1in -Top 2.55in -Width 1.8in -Height 0.9in -FillColor '#DCFCE7'
    VisioConnector -From request -To approve -FromSide Right -ToSide Left -EndArrow Triangle
    VisioConnector -From approve -To deliver -FromSide Right -ToSide Left -EndArrow Triangle
}
