$fields = @(
    [pscustomobject]@{ Field = 'request_id'; Type = 'string';   Constraint = 'Required; unique';                Meaning = 'Stable identifier, for example SR-2048' }
    [pscustomobject]@{ Field = 'status';     Type = 'string';   Constraint = 'new | active | waiting | closed'; Meaning = 'Current workflow state' }
    [pscustomobject]@{ Field = 'owner';      Type = 'string';   Constraint = 'Required while active';           Meaning = 'Team responsible for the next action' }
    [pscustomobject]@{ Field = 'opened_at';  Type = 'datetime'; Constraint = 'ISO 8601 UTC';                    Meaning = 'When the request entered the service' }
    [pscustomobject]@{ Field = 'age_days';   Type = 'integer';  Constraint = 'Zero or greater';                 Meaning = 'Whole elapsed days at export time' }
)

New-OfficeMarkdown -Path .\data-dictionary.md {
    MarkdownHeading 'Service request export dictionary' -Level 1
    MarkdownParagraph 'Schema 1.0 / one record per request / UTF-8 JSON Lines'

    MarkdownHeading 'Fields' -Level 2
    MarkdownTable $fields

    MarkdownHeading 'Sample record' -Level 2
    MarkdownCode -Language json -Text @'
{
  "request_id": "SR-2048",
  "status": "active",
  "owner": "Support",
  "opened_at": "2026-09-01T09:00:00Z",
  "age_days": 2
}
'@

    MarkdownHeading 'Consumer rules' -Level 2
    MarkdownList @(
        'Treat request_id as an identifier, not a number.'
        'Preserve unknown fields when forwarding records.'
        'Reject negative age_days and report the source record.'
        'Use opened_at for time-based analysis; age_days is a snapshot.'
    )
    MarkdownCallout -Kind note -Title 'Schema changes' -Text 'New fields are added at the end of a record. A renamed or removed field raises the schema version.'
}
