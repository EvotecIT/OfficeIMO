New-OfficeWord -Path .\Payment-terms.docx {
    Add-OfficeWordParagraph -Style Heading1 -Text 'Payment terms'
    Add-OfficeWordParagraph -Text 'Payment is due within 14 days.'
}

Read-OfficeDocument -Path .\Payment-terms.docx | Select-Object -ExpandProperty Markdown
Search-OfficeDocument -Path . -Pattern 'Payment' -Recurse
