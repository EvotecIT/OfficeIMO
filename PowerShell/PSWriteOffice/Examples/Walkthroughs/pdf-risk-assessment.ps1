# The rating keeps its word, so the table still reads without colour.
function Rating([string] $Value) {
    $color = @{ High = '#B42318'; Medium = '#9A6700'; Low = '#067647' }[$Value]
    New-OfficePdfTableCell $Value -Bold -Color $color
}

$risks = @(
    , @('Queue owner unavailable', (Rating Medium), (Rating Medium), 'Name a deputy', 'Operations')
    , @('Pilot access incomplete', (Rating High), (Rating Medium), 'Verify accounts before day one', 'Platform')
    , @('Recovery untested', (Rating Low), (Rating High), 'Complete restore exercise', 'Engineering')
    , @('Success measure unclear', (Rating Medium), (Rating High), 'Agree baseline and metric', 'Product')
)

New-OfficePdf -Path .\risk-review.pdf -Theme Modern {
    Set-OfficePdfDocumentProperty -Title 'Pilot delivery risk review'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'Pilot delivery risk review'
    PdfText 'Northwind · Request portal · Review 03' -Size 9 -Color '#667085'
    PdfParagraph 'Use likelihood and impact to prioritise discussion, then record a specific control and an owner. Ratings are agreed in the weekly delivery review.'

    PdfHeading 'Open risks' -Level 2
    PdfTable $risks -TableStyle Report -Header Risk, Likelihood, Impact, Control, Owner -ColumnWeight 2, 1.1, 1, 2, 1.2

    PdfHeading 'Decision before expansion' -Level 2
    PdfPanel {
        PdfText 'Hold the next group until access and recovery are verified.' -Bold
        PdfText "`nThe sponsor records the acceptance decision; a low score alone is not approval."
    }

    PdfHeading 'Review discipline' -Level 2
    PdfList -Items @(
        'Revisit ratings when evidence changes.'
        'Keep the control, owner and verification date together.'
        'Close a risk only after the control is observed.'
    )
    PdfText 'Next review: 24 September 2026. Send changes to the delivery lead.' -Size 9 -Color '#667085'
}
