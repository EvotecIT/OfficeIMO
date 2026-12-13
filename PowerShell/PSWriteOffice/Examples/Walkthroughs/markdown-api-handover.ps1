$fields = @(
    [pscustomobject]@{ Field = 'title';     Required = 'Yes'; Meaning = 'Short description of the requested outcome' }
    [pscustomobject]@{ Field = 'category';  Required = 'Yes'; Meaning = 'Routing category agreed with the service owner' }
    [pscustomobject]@{ Field = 'requester'; Required = 'Yes'; Meaning = 'Stable caller-owned reference' }
)

$responses = @(
    [pscustomobject]@{ Response = '400 - Invalid payload';         'Caller action' = 'Correct the named field before sending another request' }
    [pscustomobject]@{ Response = '401 - Authentication required'; 'Caller action' = 'Check the configured identity and credential lifetime' }
    [pscustomobject]@{ Response = '429 - Rate limited';            'Caller action' = 'Respect the agreed retry delay and avoid parallel retries' }
    [pscustomobject]@{ Response = '503 - Service unavailable';     'Caller action' = 'Use a bounded retry policy and contact the service owner' }
)

New-OfficeMarkdown -Path .\api-handover.md {
    MarkdownHeading 'Request API handover' -Level 1
    MarkdownParagraph 'How to create a request in the Northwind request service, read the answer and handle a refusal.'

    MarkdownHeading 'Create a request' -Level 2
    MarkdownParagraph 'Send a title, category, and requester reference. The service returns the request identifier and initial status.'
    MarkdownCode -Language http -Text @'
POST /requests
Content-Type: application/json

{
  "title": "Prepare a new workspace",
  "category": "equipment",
  "requester": "team-delivery"
}
'@

    MarkdownHeading 'Field contract' -Level 2
    MarkdownTable $fields

    MarkdownHeading 'Read the response' -Level 2
    MarkdownCode -Language json -Text @'
{
  "id": "REQ-1042",
  "status": "submitted"
}
'@
    MarkdownCallout -Kind note -Title 'Integration checklist' -Text 'Agree authentication, retry behavior, validation errors, and rate limits with the service owner.'

    MarkdownHeading 'Support handover' -Level 2
    MarkdownParagraph 'Record the integration owner, an escalation route, and a representative successful request before enabling a production caller.'

    MarkdownHeading 'Handle an unsuccessful request' -Level 2
    MarkdownTable $responses

    MarkdownHeading 'Record a handover example' -Level 2
    MarkdownCode -Language text -Text @'
Environment: test
Caller: workspace-intake
Request: REQ-1042
Result: submitted
Integration owner: Workplace team
Service contact: Operations queue
'@

    MarkdownHeading 'Before enabling the caller' -Level 2
    MarkdownList @(
        'Verify one accepted request and one rejected request.'
        'Agree how to detect and prevent duplicate submissions.'
        'Keep credentials and personal data out of diagnostic logs.'
        'Confirm the support route and the first review date.'
    )
}
