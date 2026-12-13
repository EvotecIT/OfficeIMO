New-OfficePdf -Path .\Report.pdf { Add-OfficePdfHeading -Text 'Quarterly report' }

# Print on the default printer.
Send-OfficePrintJob -Path .\Report.pdf

# Pick a printer from the list, check the settings, then print.
Get-OfficePrinter
Test-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' -Page '1' -Duplex LongEdge
Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' -Page '1' -Duplex LongEdge
