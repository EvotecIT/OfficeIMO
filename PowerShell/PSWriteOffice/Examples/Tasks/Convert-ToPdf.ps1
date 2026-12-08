New-OfficeWord -Path .\Offer.docx { Add-OfficeWordParagraph -Text 'Offer for Northwind Traders' }

Convert-OfficeDocument -Path .\Offer.docx -OutputPath .\Offer.pdf

# Convert every Word document in the folder.
Convert-OfficeDocument -Path .\*.docx -OutputDirectory .\Pdf -To Pdf
