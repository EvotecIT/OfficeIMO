$people = @(
    [pscustomobject]@{ Name = 'Maya Ellis';  Role = 'Facilitator'; Team = 'Service design' }
    [pscustomobject]@{ Name = 'Leon Brooks'; Role = 'Participant'; Team = 'Operations' }
)

New-OfficePdf -Path .\event-badges.pdf -Theme Modern -Size 10 {
    Set-OfficePdfDocumentProperty -Title 'Workshop event badges'
    Set-OfficePdfPageSetup -Width 340 -Height 255 -Margin 24

    foreach ($person in $people) {
        if ($person -ne $people[0]) { PdfPageBreak }
        PdfText 'Northwind · Community workshop' -Size 8.5 -Color '#667085'
        PdfHorizontalRule -StrokeWidth 2 -StrokeColor '#3E63DD' -SpacingBefore 8 -SpacingAfter 14
        PdfHeading $person.Name
        PdfText $person.Role -Bold -Size 13 -Color '#3E63DD'
        PdfParagraph $person.Team -Color '#667085'
        PdfPanel '14 October 2026 · Copenhagen'
    }
}
