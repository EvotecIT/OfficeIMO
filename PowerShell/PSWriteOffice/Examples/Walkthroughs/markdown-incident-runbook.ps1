$checks = @(
    [pscustomobject]@{ Observation = 'All users affected';     'Next check' = 'Service health and dependencies';            Owner = 'Operations' }
    [pscustomobject]@{ Observation = 'One group affected';     'Next check' = 'Access and routing';                         Owner = 'Support' }
    [pscustomobject]@{ Observation = 'Failure after a change'; 'Next check' = 'Deployment evidence and rollback readiness'; Owner = 'Engineering' }
)

New-OfficeMarkdown -Path .\incident-runbook.md {
    MarkdownHeading 'Service incident runbook' -Level 1
    MarkdownParagraph 'Maintained by Operations for the Northwind request portal.'
    MarkdownCallout -Kind warning -Title 'Before changing the service' -Text 'Confirm impact and name the incident owner. Record evidence before restarting components.'

    MarkdownHeading '1. Establish the situation' -Level 2
    MarkdownList @(
        'Record the first observed failure and the affected user groups.'
        'Check whether a deployment or configuration change preceded the failure.'
        'Open an incident record and agree the next update time.'
    )

    MarkdownHeading '2. Choose the next check' -Level 2
    MarkdownTable $checks

    MarkdownHeading '3. Communicate' -Level 2
    MarkdownCode -Language text -Text @'
Impact: <what users cannot do>
Owner: <named coordinator>
Next action: <specific check>
Next update: <time>
'@

    MarkdownHeading '4. Close with evidence' -Level 2
    MarkdownParagraph 'Confirm recovery with an affected user, record the timeline, and assign follow-up actions.'
}
