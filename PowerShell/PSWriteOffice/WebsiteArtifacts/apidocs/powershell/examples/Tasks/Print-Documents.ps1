Get-OfficePrinter

New-OfficePdf -Path .\Report.pdf { Add-OfficePdfHeading -Text 'Quarterly report' }

Send-OfficePrinter -Path .\Report.pdf -PrinterName 'Office printer' -Page '1' -Duplex LongEdge
