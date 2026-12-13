$gates = @(
    [pscustomobject]@{ Gate = 'Qualification'; Owner = 'Engineering';   Evidence = 'Current candidate checks' }
    [pscustomobject]@{ Gate = 'Operations';    Owner = 'Service owner'; Evidence = 'Recovery rehearsal' }
    [pscustomobject]@{ Gate = 'Approval';      Owner = 'Release owner'; Evidence = 'Recorded decision and conditions' }
)

$rollback = @(
    [pscustomobject]@{ Record = 'Previous artifact'; Value = 'Record the verified identity' }
    [pscustomobject]@{ Record = 'Recovery trigger';  Value = 'Agreed service-health threshold' }
    [pscustomobject]@{ Record = 'Recovery owner';    Value = 'Name before the release window' }
)

New-OfficeMarkdown -Path .\release-checklist.md {
    MarkdownHeading 'Release readiness checklist' -Level 1
    MarkdownParagraph 'Northwind request portal, version 1.4'

    MarkdownHeading 'Verify the candidate' -Level 2
    MarkdownTaskList @(
        'Record the exact source and artifact identities'
        'Run the supported-path smoke checks'
        'Review migration and recovery steps'
        'Confirm the support owner and release window'
    )

    MarkdownHeading 'Release gates' -Level 2
    MarkdownTable $gates

    MarkdownHeading 'Rollback record' -Level 2
    MarkdownTable $rollback

    MarkdownHeading 'After the window' -Level 2
    MarkdownTaskList @(
        'Verify the deployed identity'
        'Observe the agreed service checks'
        'Record the outcome and remaining actions'
    )
}
