Import-Module PSWriteOffice -ErrorAction Stop
$documents = Join-Path $PSScriptRoot '..\Documents'
$null = New-Item -Path $documents -ItemType Directory -Force
$path = Join-Path $documents 'Word-Find.docx'

New-OfficeWord -Path $path {
    Add-OfficeWordParagraph -Text 'Hello from PSWriteOffice'
}

$doc = Open-OfficeWord -Path $path
try {
    $paragraph = Add-OfficeWordParagraph -Document $doc -Text 'Page' -PassThru
    Add-OfficeWordBookmark -Paragraph $paragraph -Name 'Bookmark1'
    Add-OfficeWordField -Paragraph $paragraph -Type Page
} finally {
    Save-OfficeWord -Document $doc
    Close-OfficeWord -Document $doc
}

Get-OfficeWordParagraph -Path $path -Pattern 'Hello' -SimpleMatch
Get-OfficeWordBookmark -Path $path
Get-OfficeWordField -Path $path -FieldType Page
