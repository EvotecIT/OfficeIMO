$actions = @(
    [pscustomobject]@{ Action = 'Complete recovery exercise'; Owner = 'Operations';  Due = 'Tuesday' }
    [pscustomobject]@{ Action = 'Close access issues';        Owner = 'Engineering'; Due = 'Wednesday' }
    [pscustomobject]@{ Action = 'Review pilot expansion';     Owner = 'Product';     Due = 'Friday' }
)

New-OfficePdf -Path .\weekly-brief.pdf -Theme Modern {
    Set-OfficePdfDocumentProperty -Title 'The week in delivery'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'The week in delivery'
    PdfText 'Northwind · Week 38 · 2026' -Size 9 -Color '#667085'
    PdfPanel {
        PdfText "Decision for this week`n" -Bold
        PdfText 'Approve the second pilot group after the recovery exercise is complete.'
    }

    PdfHeading 'Progress' -Level 2
    PdfList -Items @(
        'The first pilot group completed 48 requests.'
        'The team reduced the oldest queue from 16 items to 5.'
        'The receiving team completed its first supported handover.'
    )

    PdfHeading 'Watch closely' -Level 2
    PdfParagraph {
        PdfText 'At risk: ' -Bold -Color '#9A6700'
        PdfText 'two access issues remain open. Keep a named escalation contact available during the next pilot session.'
    }

    PdfHeading 'Next actions' -Level 2
    PdfTable $actions -TableStyle Report
    PdfText 'Next brief: Friday 25 September. Send updates to the delivery lead by Thursday noon.' -Size 9 -Color '#667085'
}
