New-OfficePdf -Path .\Service-review.pdf { Add-OfficePdfParagraph -Text 'Internal service review' }

$password = Read-Host -AsSecureString -Prompt 'Password to open the PDF'
Protect-OfficeDocument -Path .\Service-review.pdf -Encrypt -Password $password -OutputPath .\Service-review-protected.pdf
