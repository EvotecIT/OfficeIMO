param(
    [Parameter(Position = 0)]
    [string[]] $Path = @('.\Evidence'),

    [Parameter(Position = 1)]
    [string] $Query = 'retention period'
)

# Search-OfficeDocument discovers every registered format when -Extension is omitted.
# The same run can therefore cover Word, Excel, PowerPoint, PDF, PST, OST, EML,
# Markdown, OpenDocument, RTF, Visio, archives, and the other Reader adapters.
$readErrors = @()
$matches = @(Search-OfficeDocument `
        -Path $Path `
        -Recurse `
        -Pattern $Query `
        -MaxStoreItems 25000 `
        -MaxResults 100 `
        -ThrottleLimit 4 `
        -IncludePageLocations `
        -ErrorVariable +readErrors `
        -ErrorAction SilentlyContinue)

$matches |
    Sort-Object Path, Location, StartIndex |
    Select-Object Path, DocumentType, Match, Location, Pages,
        DocumentLimitReached, SourceLimitReached, SearchLimitReached |
    Format-Table -AutoSize

$matches |
    Group-Object DocumentType |
    Sort-Object Name |
    Select-Object Name, Count |
    Format-Table -AutoSize

if ($readErrors.Count -gt 0) {
    Write-Warning "$($readErrors.Count) input file(s) could not be read. Other files were still searched."
    $readErrors | ForEach-Object {
        [pscustomobject]@{
            Path    = $_.TargetObject
            Message = $_.Exception.Message
        }
    } | Format-Table -AutoSize
}

# Every selected file is searched. To search whole mailboxes and return every match, use:
# -MaxStoreItems 0 -MaxResults 0
