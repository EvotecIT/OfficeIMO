New-OfficePdf -Path .\maintenance-job-card.pdf -Theme Modern {
    Set-OfficePdfDocumentProperty -Title 'Maintenance job card'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'Maintenance job card'
    PdfText 'Northwind · Workplace operations · Form WO-07' -Size 9 -Color '#667085'
    PdfPanel {
        PdfText "Scope`n" -Bold
        PdfText 'Record the authorised work and its result. Follow the site safety procedure and stop if the equipment is not isolated.'
    }

    PdfHeading 'Work order' -Level 2
    PdfText 'Reference and asset' -Bold
    PdfFormField 'job-reference' -Value 'WO-018 / ROOM-04' -Width 300 -Size 11
    PdfText 'Assigned technician' -Bold
    PdfFormField 'technician' -Width 300 -Size 11
    PdfText 'Planned work' -Bold
    PdfFormField 'planned-work' -Value 'Inspect the meeting-room display and record the connection test.' -Width 450 -Size 11

    PdfHeading 'Record the result' -Level 2
    PdfText 'Work completed' -Bold
    PdfFormField 'completed-work' -Width 450 -Height 48 -Size 11
    PdfText 'Outcome' -Bold
    PdfFormField 'outcome' -Type Choice -Option 'Awaiting work', 'Completed', 'Follow-up needed' -Value 'Awaiting work' -Width 260 -Size 11
    PdfRow -Gap 8 {
        PdfColumn -Width 16 { PdfFormField 'handover-acknowledged' -Type CheckBox }
        PdfColumn { PdfParagraph 'Handover acknowledged' }
    }
    PdfText 'Follow-up owner and date' -Bold
    PdfFormField 'follow-up' -Width 450 -Size 11
}
