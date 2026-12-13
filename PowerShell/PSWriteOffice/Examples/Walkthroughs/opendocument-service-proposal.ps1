$text = @{ Font = 'Carlito'; Size = 11 }
$heading = @{ Font = 'Carlito'; Size = 15; Color = '#17365D' }
$deliverables = @(
    [pscustomobject]@{ Name = 'Current service map';     Owner = 'Operations';  Acceptance = 'Reviewed by the owners of each request queue.' }
    [pscustomobject]@{ Name = 'Proposed intake journey'; Owner = 'Product';     Acceptance = 'Tested with five representative requests.' }
    [pscustomobject]@{ Name = 'Implementation estimate'; Owner = 'Engineering'; Acceptance = 'Dependencies, assumptions and effort are stated.' }
)

New-OfficeOpenDocument -Path .\service-proposal.odt -Kind Text {
    OpenDocumentHeading 'Service improvement proposal' -Level 1 -Font Carlito -Size 26 -Color '#17365D'
    OpenDocumentParagraph 'NORTHWIND / OPERATIONS / PROPOSAL 014' @text

    OpenDocumentHeading 'The proposed outcome' -Level 2 @heading
    OpenDocumentParagraph 'Reduce avoidable request handoffs by giving each service a clear intake path, named owner and agreed escalation route.' @text
    OpenDocumentParagraph 'Decision requested: approve a two-week discovery phase before committing to implementation.' -Bold -Color '#2563EB' @text

    OpenDocumentHeading 'Deliverables' -Level 2 @heading
    foreach ($item in $deliverables) {
        OpenDocumentParagraph "$($item.Name) / $($item.Owner)" -Bold @text
        OpenDocumentParagraph $item.Acceptance @text
    }

    OpenDocumentHeading 'Assumptions and exclusions' -Level 2 @heading
    OpenDocumentParagraph 'Queue owners are available for interviews. Discovery uses anonymized request examples. Procurement, platform replacement and production changes are outside this proposal.' @text

    OpenDocumentHeading 'Next step' -Level 2 @heading
    OpenDocumentParagraph 'Name the sponsor, agree the discovery dates and confirm who accepts each deliverable.' @text
}
