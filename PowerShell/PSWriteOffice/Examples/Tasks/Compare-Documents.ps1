New-OfficeWord -Path .\Contract-v1.docx { Add-OfficeWordParagraph -Text 'Payment is due within 30 days.' }
New-OfficeWord -Path .\Contract-v2.docx { Add-OfficeWordParagraph -Text 'Payment is due within 14 days.' }

Compare-OfficeDocument -ReferencePath .\Contract-v1.docx -DifferencePath .\Contract-v2.docx -OutputPath .\Contract-redline.docx
