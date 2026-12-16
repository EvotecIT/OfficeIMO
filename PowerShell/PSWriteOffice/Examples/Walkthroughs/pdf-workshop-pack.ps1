$agenda = @(
    [pscustomobject]@{ Time = '09:00'; Session = 'Current journey';       Output = 'Shared map' }
    [pscustomobject]@{ Time = '09:45'; Session = 'Friction and evidence'; Output = 'Ranked pain points' }
    [pscustomobject]@{ Time = '10:45'; Session = 'Options and trade-offs'; Output = 'Three candidates' }
    [pscustomobject]@{ Time = '11:30'; Session = 'Commitments';           Output = 'Action list' }
)

New-OfficePdf -Path .\workshop-pack.pdf -Theme Modern {
    Set-OfficePdfDocumentProperty -Title 'Service design workshop pack'
    Set-OfficePdfHeader 'Northwind · Service design' -Alignment Left
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Right

    PdfHeading 'Service design workshop'
    PdfText 'A half-day session to turn service feedback into a delivery plan.' -Size 12 -Color '#3E63DD'
    PdfHeading 'What we will leave with' -Level 2
    PdfList -Items 'One agreed service journey', 'Three prioritized improvements', 'An owner and next step for each improvement'
    PdfHeading 'Agenda' -Level 2
    PdfTable $agenda -TableStyle Report

    PdfPageBreak
    PdfHeading 'Exercise sheet'
    PdfHeading '1. Describe one difficult moment' -Level 3
    PdfParagraph 'Who is trying to do what, and where do they get stuck? Use an observed example.'
    PdfSpacer -Height 130
    PdfHorizontalRule -StrokeWidth 0.5 -StrokeColor '#D0D5DD' -SpacingBefore 0 -SpacingAfter 18
    PdfHeading '2. Propose the smallest useful change' -Level 3
    PdfParagraph 'Describe what the person will be able to do after the change.'
    PdfSpacer -Height 130
    PdfHorizontalRule -StrokeWidth 0.5 -StrokeColor '#D0D5DD' -SpacingBefore 0 -SpacingAfter 18
    PdfHeading '3. Choose the first check' -Level 3
    PdfParagraph 'What evidence would show that the change helped? Who will collect it?'
}
