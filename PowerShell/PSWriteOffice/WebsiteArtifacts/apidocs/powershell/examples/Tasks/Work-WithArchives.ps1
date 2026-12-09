New-Item -ItemType Directory -Path .\Site -Force | Out-Null
Set-Content -Path .\Site\index.html -Value '<h1>Status</h1>'
Compress-Archive -Path .\Site\* -DestinationPath .\Site.zip -Force

Get-OfficeArchive -LiteralPath .\Site.zip -Verify |
    Select-Object @{ Name = 'Path'; Expression = { $_.Entry.Path } }, @{ Name = 'Length'; Expression = { $_.Entry.Length } }, Status, IntegrityChecks
# Expand-OfficeArchive needs a new or empty destination, so a rerun starts from a clean folder.
Remove-Item -LiteralPath .\Site-copy -Recurse -Force -ErrorAction SilentlyContinue
Expand-OfficeArchive -LiteralPath .\Site.zip -Destination .\Site-copy
