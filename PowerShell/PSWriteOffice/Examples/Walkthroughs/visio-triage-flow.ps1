$step = @{ Width = '2.6in'; Height = '0.9in'; FillColor = '#237F75'; StrokeColor = '#1B635B'; Color = 'White'; Bold = $true; Size = 11 }
$end = @{ Width = '2.6in'; Height = '0.9in'; FillColor = '#5E9E47'; StrokeColor = '#3F7A2B'; Color = 'White'; Bold = $true; Size = 11 }

New-OfficeVisio -Path .\support-triage.vsdx -PageName 'Support triage' -Width 6.6in -Height 10in {
    VisioShape 'Request received' -Type Ellipse -Key received -Left 3.6in -Top 0.35in @end
    VisioShape 'Confirm scope and impact' -Key classify -Left 3.6in -Top 1.95in @step
    VisioShape 'Assign owner and investigate' -Key investigate -Left 3.6in -Top 3.55in @step
    VisioShape 'Verify with requester' -Key verify -Left 3.6in -Top 5.15in @step
    VisioShape 'Outcome accepted?' -Type Diamond -Key resolved -Left 3.6in -Top 6.7in -Width 2.6in -Height 1.4in -FillColor '#E89B2C' -StrokeColor '#B5721A' -Bold -Size 11
    VisioShape 'Record result and close' -Type Ellipse -Key closed -Left 3.6in -Top 8.75in @end
    VisioShape 'Note what is still open' -Key open -Left 0.4in -Top 6.95in @step

    $route = @{ StrokeColor = '#237F75'; StrokeWidth = 1.5; EndArrow = 'Triangle' }
    VisioConnector -From received -To classify @route
    VisioConnector -From classify -To investigate @route
    VisioConnector -From investigate -To verify @route
    VisioConnector -From verify -To resolved @route
    VisioConnector -From resolved -To closed -Label 'Yes' @route
    VisioConnector -From resolved -To open -FromSide Left -ToSide Right -Label 'No' @route
    VisioConnector -From open -To investigate -Kind Elbow -FromSide Top -ToSide Left @route
}
