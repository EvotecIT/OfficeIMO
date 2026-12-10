New-OfficeWord -Path .\Offer.docx { Add-OfficeWordParagraph -Text 'Offer for Northwind Traders' }

(Get-OfficeDocumentInfo -Path .\Offer.docx -HiddenData).HiddenData.Findings

# The default categories keep tracked changes, hidden content, attachments and provenance; select them explicitly.
$options = New-OfficeHiddenDataOptions -Kind All -TrackedChanges AcceptAll
$report = Remove-OfficeHiddenData -Path .\Offer.docx -OutputPath .\Offer-clean.docx -Options $options
$report.Findings | Where-Object Outcome -eq 'Retained' | Select-Object Kind, Location, Reason, Note
