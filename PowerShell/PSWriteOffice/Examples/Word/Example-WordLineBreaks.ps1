Import-Module PSWriteOffice -ErrorAction Stop
$documents = Join-Path $PSScriptRoot '..\Documents'
$null = New-Item -Path $documents -ItemType Directory -Force
$path = Join-Path $documents 'Example-WordLineBreaks.docx'
$document = New-OfficeWord -Path $path

# Add-OfficeWordBreak creates a same-paragraph line break similar to Shift+Enter in Word.
$paragraph = Add-OfficeWordParagraph -Document $document -Text 'Line 1 in the same paragraph' -PassThru
Add-OfficeWordBreak -Paragraph $paragraph
Add-OfficeWordText -Paragraph $paragraph -Text 'Line 2 after the line break'
Add-OfficeWordBreak -Paragraph $paragraph
Add-OfficeWordText -Paragraph $paragraph -Text 'Line 3 still in the same paragraph'

# An empty paragraph creates a visible blank line.
Add-OfficeWordParagraph -Document $document
Add-OfficeWordParagraph -Document $document -Text 'This text comes after an empty paragraph break.'

Save-OfficeWord -Document $document
Close-OfficeWord -Document $document

Write-Host "Document saved to $path"
