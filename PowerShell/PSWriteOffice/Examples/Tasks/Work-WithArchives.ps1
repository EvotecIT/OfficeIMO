New-Item -ItemType Directory -Path .\Site -Force | Out-Null
Set-Content -Path .\Site\index.html -Value '<h1>Status</h1>'
Compress-Archive -Path .\Site\* -DestinationPath .\Site.zip -Force

Get-OfficeArchive -LiteralPath .\Site.zip -Verify | Select-Object Path, Length, Compression
Expand-OfficeArchive -LiteralPath .\Site.zip -Destination .\Site-copy
