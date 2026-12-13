Get-OfficePrinter

New-OfficePdf -Path .\Report.pdf { Add-OfficePdfHeading -Text 'Quarterly report' }

# Replace 'Office printer' with a Name from the Get-OfficePrinter list.
Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' -Page '1' -Duplex LongEdge
