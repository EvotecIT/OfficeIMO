Get-OfficePrinter

New-OfficePdf -Path .\Report.pdf { Add-OfficePdfHeading -Text 'Quarterly report' }

# Preview the sheets without printing, then send the same job to a printer.
Send-OfficePrinter -Path .\Report.pdf -PrinterName 'Office printer' -PagesPerSheet 2 -OutputPath .\Report-preview.pdf
Send-OfficePrinter -Path .\Report.pdf -PrinterName 'Office printer' -PagesPerSheet 2 -Duplex LongEdge
