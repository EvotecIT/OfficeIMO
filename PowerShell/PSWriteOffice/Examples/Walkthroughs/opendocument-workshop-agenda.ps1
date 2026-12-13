$text = @{ Font = 'Carlito'; Size = 11 }
$heading = @{ Font = 'Carlito'; Size = 15; Color = '#17365D' }
$agenda = @(
    [pscustomobject]@{ Time = '00–10'; Title = 'Frame the problem';       Outcome = 'Agree the outcome and boundaries.' }
    [pscustomobject]@{ Time = '10–30'; Title = 'Map the current journey'; Outcome = 'Make handoffs and waiting points visible.' }
    [pscustomobject]@{ Time = '30–55'; Title = 'Design the next journey'; Outcome = 'Name roles and decision points.' }
    [pscustomobject]@{ Time = '55–75'; Title = 'Test two scenarios';      Outcome = 'Record exceptions and open questions.' }
    [pscustomobject]@{ Time = '75–90'; Title = 'Commit next actions';     Outcome = 'Agree owners, dates and a review point.' }
)

New-OfficeOpenDocument -Path .\workshop-agenda.odt -Kind Text {
    OpenDocumentHeading 'Service design workshop' -Level 1 -Font Carlito -Size 26 -Color '#17365D'
    OpenDocumentParagraph '90 minutes / six participants / facilitator: Jordan Lee' @text

    OpenDocumentHeading 'Outcome' -Level 2 @heading
    OpenDocumentParagraph 'Agree one request journey, identify the unresolved decisions and leave with named owners for the next actions.' @text

    OpenDocumentHeading 'Agenda' -Level 2 @heading
    foreach ($activity in $agenda) {
        OpenDocumentParagraph "$($activity.Time)  $($activity.Title)" -Bold -Color '#2563EB' @text
        OpenDocumentParagraph $activity.Outcome @text
    }

    OpenDocumentHeading 'Preparation' -Level 2 @heading
    OpenDocumentParagraph 'Bring two anonymized requests: one routine case and one that needed several handoffs. Read the current service description before the session.' @text

    OpenDocumentHeading 'Capture before closing' -Level 2 @heading
    OpenDocumentParagraph 'Record the decision, owner and due date for every action. Share the agenda and the resulting notes with participants.' @text
}
