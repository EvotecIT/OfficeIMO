New-OfficePdf -Path .\Review.pdf { Add-OfficePdfHeading -Text 'Service review' }
New-OfficePdf -Path .\Appendix.pdf { Add-OfficePdfHeading -Text 'Appendix' }

Merge-OfficeDocument -Path .\Review.pdf, .\Appendix.pdf -OutputPath .\Review-pack.pdf
Move-OfficePdfPage -Path .\Review-pack.pdf -Page 2 -BeforePage 1 -OutputPath .\Review-pack-reordered.pdf
Split-OfficeDocument -Path .\Review-pack.pdf -OutputDirectory .\Pages -PageCount 1
