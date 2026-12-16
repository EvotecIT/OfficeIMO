$lead = @{ Width = '2.1in'; Height = '0.8in'; FillColor = '#2B8CDB'; StrokeColor = '#1F6DAD'; Color = 'White'; Bold = $true; Size = 10 }
$external = @{ Width = '2.0in'; Height = '0.8in'; FillColor = '#F4F0FF'; StrokeColor = '#7A5AF8'; StrokeDashStyle = 'Dash'; Color = '#42307D'; Size = 10 }
$member = @{ Width = '2.0in'; Height = '0.8in'; FillColor = '#E6F4EA'; StrokeColor = '#5E9E47'; Color = '#1D3B17'; Size = 10 }

New-OfficeVisio -Path .\service-team.vsdx -PageName 'Service team' -Width 11in -Height 6.2in {
    VisioTextBox 'Service team' -Left 3.5in -Top 0.2in -Width 4in -Height 0.4in -Bold -Size 16 -Alignment Center
    VisioShape "Maya Ellis`nService Director" -Key director -Left 4.35in -Top 1in -Width 2.3in -Height 0.8in -FillColor '#475467' -StrokeColor '#344054' -Color White -Bold -Size 10
    VisioShape "Leon Brooks`nTeam Coordinator" -Key coordinator -Left 7.65in -Top 1in @lead
    VisioShape "Sofia Chen`nDelivery Lead" -Key delivery -Left 1.75in -Top 2.7in @lead
    VisioShape "Amir Patel`nOperations Lead" -Key operations -Left 7.15in -Top 2.7in @lead

    VisioShape "Eva Morgan`nService Analyst" -Key analyst -Left 0.6in -Top 4.8in @member
    VisioShape "Jordan Lee`nService Adviser (external)" -Key adviser -Left 3.2in -Top 4.8in @external
    VisioShape "Noah Reed`nPlatform Engineer" -Key engineer -Left 6.1in -Top 4.8in @member
    VisioShape "Vacancy`nSupport Specialist" -Key support -Left 8.4in -Top 4.8in -Width 2.0in -Height 0.8in -FillColor White -StrokeColor '#98A2B3' -StrokeDashStyle Dash -Color '#475467' -Size 10

    # Each band holds the people who report to one lead.
    $band = @{ Margin = '0.2in'; HeadingHeight = '0.3in'; FillColor = '#F9FAFB'; StrokeColor = '#D0D5DD' }
    Add-OfficeVisioContainer -Key delivery-team -ShapeId analyst @band
    Add-OfficeVisioContainer -Key operations-team -ShapeId engineer, support @band
    $label = @{ Top = '4.405in'; Width = '1in'; Height = '0.25in'; Bold = $true; Color = '#475467'; Size = 10; Alignment = 'Left' }
    VisioTextBox 'Delivery' -Left 0.45in @label
    VisioTextBox 'Operations' -Left 5.95in @label

    $line = @{ Kind = 'Straight'; StrokeColor = '#667085'; StrokeWidth = 1 }
    VisioConnector -From director -To coordinator -FromSide Right -ToSide Left @line -StrokeDashStyle Dash
    'delivery', 'operations' | ForEach-Object { VisioConnector -From director -To $_ -FromSide Bottom -ToSide Top @line }
    'analyst', 'adviser' | ForEach-Object { VisioConnector -From delivery -To $_ -FromSide Bottom -ToSide Top @line }
    'engineer', 'support' | ForEach-Object { VisioConnector -From operations -To $_ -FromSide Bottom -ToSide Top @line }
}
