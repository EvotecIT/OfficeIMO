Search-OfficeDocument `
    -Path '.\Documents' `
    -Pattern 'Retention' `
    -Recurse `
    -MaxResults 0 |
    Select-Object DocumentType, Path, Match
