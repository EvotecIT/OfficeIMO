$tasks = @(
    [pscustomobject]@{ Task = 'Rotate certificates'; Owner = 'Platform'; Due = '4 Nov' }
    [pscustomobject]@{ Task = 'Review backups'; Owner = 'Operations'; Due = '9 Nov' }
)

New-OfficePdf -Path .\Service-review.pdf {
    Add-OfficePdfHeading -Text 'Service review'
    Add-OfficePdfParagraph -Text 'All scheduled checks passed. Two follow-ups remain open.'
    Add-OfficePdfTable -InputObject $tasks
}
