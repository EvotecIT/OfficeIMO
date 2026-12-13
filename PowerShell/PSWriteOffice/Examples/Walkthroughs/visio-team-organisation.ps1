$lead = @{ Width = '2.1in'; Height = '0.8in'; FillColor = '#2B8CDB'; LineColor = '#1F6DAD'; Color = 'White'; Bold = $true; Size = 10 }
$external = @{ Width = '2.0in'; Height = '0.8in'; FillColor = '#F4F0FF'; LineColor = '#7A5AF8'; LinePattern = 2; Color = '#42307D'; Size = 10 }
$member = @{ Width = '2.0in'; Height = '0.8in'; FillColor = '#E6F4EA'; LineColor = '#5E9E47'; Color = '#1D3B17'; Size = 10 }

New-OfficeVisio -Path .\service-team.vsdx -PageName 'Service team' -Width 11in -Height 6.2in {
    VisioTextBox 'Service team' -X 5.5in -Y 5.8in -Width 4in -Height 0.4in -Bold -Size 16 -Alignment Center
    VisioRectangle "Maya Ellis`nService Director" -Key director -X 5.5in -Y 4.8in -Width 2.3in -Height 0.8in -FillColor '#475467' -LineColor '#344054' -Color White -Bold -Size 10
    VisioRectangle "Leon Brooks`nTeam Coordinator" -Key coordinator -X 8.7in -Y 4.8in @lead
    VisioRectangle "Sofia Chen`nDelivery Lead" -Key delivery -X 2.8in -Y 3.1in @lead
    VisioRectangle "Amir Patel`nOperations Lead" -Key operations -X 8.2in -Y 3.1in @lead

    VisioRectangle "Eva Morgan`nService Analyst" -Key analyst -X 1.6in -Y 1.0in @member
    VisioRectangle "Jordan Lee`nService Adviser (external)" -Key adviser -X 4.2in -Y 1.0in @external
    VisioRectangle "Noah Reed`nPlatform Engineer" -Key engineer -X 7.1in -Y 1.0in @member
    VisioRectangle "Vacancy`nSupport Specialist" -Key support -X 9.4in -Y 1.0in -Width 2.0in -Height 0.8in -FillColor White -LineColor '#98A2B3' -LinePattern 2 -Color '#475467' -Size 10

    # Each band holds the people who report to one lead.
    $band = @{ Margin = '0.2in'; HeadingHeight = '0.3in'; FillColor = '#F9FAFB'; LineColor = '#D0D5DD' }
    Add-OfficeVisioContainer -Key delivery-team -ShapeId analyst @band
    Add-OfficeVisioContainer -Key operations-team -ShapeId engineer, support @band
    $label = @{ Y = '1.67in'; Width = '1in'; Height = '0.25in'; Bold = $true; Color = '#475467'; Size = 10; Alignment = 'Left' }
    VisioTextBox 'Delivery' -X 0.95in @label
    VisioTextBox 'Operations' -X 6.45in @label

    $line = @{ Kind = 'Straight'; LineColor = '#667085'; LineWeight = 1 }
    VisioConnector -From director -To coordinator -FromSide Right -ToSide Left @line -LinePattern 2
    'delivery', 'operations' | ForEach-Object { VisioConnector -From director -To $_ -FromSide Bottom -ToSide Top @line }
    'analyst', 'adviser' | ForEach-Object { VisioConnector -From delivery -To $_ -FromSide Bottom -ToSide Top @line }
    'engineer', 'support' | ForEach-Object { VisioConnector -From operations -To $_ -FromSide Bottom -ToSide Top @line }
}
