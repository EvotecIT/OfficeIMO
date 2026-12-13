$step = @{ Width = '2.6in'; Height = '0.9in'; FillColor = '#237F75'; LineColor = '#1B635B'; Color = 'White'; Bold = $true; Size = 11 }
$end = @{ Width = '2.6in'; Height = '0.9in'; FillColor = '#5E9E47'; LineColor = '#3F7A2B'; Color = 'White'; Bold = $true; Size = 11 }

New-OfficeVisio -Path .\support-triage.vsdx -PageName 'Support triage' -Width 6.6in -Height 10in {
    VisioEllipse 'Request received' -Key received -X 4.9in -Y 9.2in @end
    VisioRectangle 'Confirm scope and impact' -Key classify -X 4.9in -Y 7.6in @step
    VisioRectangle 'Assign owner and investigate' -Key investigate -X 4.9in -Y 6.0in @step
    VisioRectangle 'Verify with requester' -Key verify -X 4.9in -Y 4.4in @step
    VisioDiamond 'Outcome accepted?' -Key resolved -X 4.9in -Y 2.6in -Width 2.6in -Height 1.4in -FillColor '#E89B2C' -LineColor '#B5721A' -Bold -Size 11
    VisioEllipse 'Record result and close' -Key closed -X 4.9in -Y 0.8in @end
    VisioRectangle 'Note what is still open' -Key open -X 1.7in -Y 2.6in @step

    $route = @{ LineColor = '#237F75'; LineWeight = 1.5; EndArrow = 'Triangle' }
    VisioConnector -From received -To classify @route
    VisioConnector -From classify -To investigate @route
    VisioConnector -From investigate -To verify @route
    VisioConnector -From verify -To resolved @route
    VisioConnector -From resolved -To closed -Label 'Yes' @route
    VisioConnector -From resolved -To open -FromSide Left -ToSide Right -Label 'No' @route
    VisioConnector -From open -To investigate -Kind RightAngle -FromSide Top -ToSide Left @route
}
