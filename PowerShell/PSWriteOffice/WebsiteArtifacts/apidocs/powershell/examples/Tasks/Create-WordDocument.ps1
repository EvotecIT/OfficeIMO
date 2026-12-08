$milestones = @(
    [pscustomobject]@{ Name = 'Discovery'; Owner = 'Product'; Status = 'Done' }
    [pscustomobject]@{ Name = 'Pilot'; Owner = 'Operations'; Status = 'At risk' }
    [pscustomobject]@{ Name = 'Rollout'; Owner = 'IT'; Status = 'Planned' }
)

New-OfficeWord -Path .\Status.docx {
    Add-OfficeWordParagraph -Style Heading1 -Text 'Northwind migration'
    Add-OfficeWordParagraph -Text 'Overall status: on track'
    Add-OfficeWordTable -InputObject $milestones -Style GridTable4Accent1
}
