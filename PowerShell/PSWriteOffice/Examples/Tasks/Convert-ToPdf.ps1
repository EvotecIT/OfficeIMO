New-OfficeWord -Path .\Offer.docx { Add-OfficeWordParagraph -Text 'Offer for Northwind Traders' }

Convert-OfficeDocument -Path .\Offer.docx -OutputPath .\Offer.pdf

# Convert every Word and Excel file in a folder.
Convert-OfficeDocument -Path .\*.docx, .\*.xlsx -OutputDirectory .\Pdf -To Pdf
