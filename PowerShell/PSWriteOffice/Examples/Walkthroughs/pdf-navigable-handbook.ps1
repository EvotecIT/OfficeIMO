$session = @(
    [pscustomobject]@{ Segment = 'Welcome';       Minutes = 10; Purpose = 'Set expectations and introduce the team' }
    [pscustomobject]@{ Segment = 'Demonstration'; Minutes = 20; Purpose = 'Show one complete workflow' }
    [pscustomobject]@{ Segment = 'Practice';      Minutes = 35; Purpose = 'Let participants apply the technique' }
    [pscustomobject]@{ Segment = 'Review';        Minutes = 10; Purpose = 'Capture questions and next steps' }
)

New-OfficePdf -Path .\workshop-handbook.pdf -Theme Modern -CreateOutlineFromHeadings -PageMode UseOutlines {
    Set-OfficePdfDocumentProperty -Title 'Community workshop handbook'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'Community workshop handbook'
    PdfText 'A practical reference for hosts, facilitators and volunteers.' -Size 12 -Color '#3E63DD'

    PdfHeading 'Contents' -Level 2
    PdfText 'Before participants arrive' -LinkBookmark 'prepare' -Color '#3E63DD'
    PdfText 'Run the session' -LinkBookmark 'run' -Color '#3E63DD'
    PdfText 'Close and follow up' -LinkBookmark 'close' -Color '#3E63DD'

    PdfBookmark 'prepare'
    PdfHeading 'Before participants arrive'
    PdfList -Items 'Check access, seating and the sign-in desk.', 'Test the demonstration equipment.', 'Name the person who handles questions and changes.'

    PdfBookmark 'run'
    PdfHeading 'Run the session'
    PdfParagraph 'Explain the outcome, demonstrate one complete example and leave time for participants to try it themselves.'
    PdfTable $session -TableStyle Report -ColumnWeight 1.3, 1, 3

    PdfPageBreak
    PdfBookmark 'close'
    PdfHeading 'Close and follow up'
    PdfParagraph 'Finish with an outcome participants can keep: an example file, a checklist or a clear next action.'
    PdfHeading 'Before leaving' -Level 2
    PdfList -Items 'Collect shared equipment and remove temporary accounts.', 'Record unanswered questions with named follow-up owners.', 'Share the promised materials through the agreed channel.'
    PdfHeading 'Review the workshop' -Level 2
    PdfParagraph 'Compare the planned outcome with what participants completed. Separate problems with the exercise from problems with the room or equipment.'
    PdfParagraph 'Use the contents list or the bookmarks panel to return to a section.'
}
