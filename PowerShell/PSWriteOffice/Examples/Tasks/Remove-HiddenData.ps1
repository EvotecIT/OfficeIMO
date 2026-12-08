New-OfficeWord -Path .\Offer.docx { Add-OfficeWordParagraph -Text 'Offer for Northwind Traders' }

Get-OfficeHiddenData -Path .\Offer.docx
Remove-OfficeHiddenData -Path .\Offer.docx -OutputPath .\Offer-clean.docx
