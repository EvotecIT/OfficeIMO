New-OfficeWord -Path .\Offer.docx {
    Add-OfficeWordParagraph -Style Heading1 -Text 'Offer'
    Add-OfficeWordParagraph -Text 'Payment is due within 14 days.'
}

Read-OfficeDocument -Path .\Offer.docx | Select-Object -ExpandProperty Markdown
Search-OfficeDocument -Path . -Pattern 'Payment' -Recurse
