New-OfficePdf -Path .\equipment-inspection.pdf -Theme Modern -Size 10 {
    Set-OfficePdfDocumentProperty -Title 'Equipment inspection'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'Equipment inspection'
    PdfText 'Northwind · Workplace operations · Form WO-12' -Size 9 -Color '#667085'
    PdfParagraph 'Record the inspection before returning equipment to the shared pool. Complete every field before you save.'

    PdfHeading 'Asset and inspector' -Level 2
    PdfText 'Asset identifier' -Bold
    PdfFormField 'asset-id' -Value 'NW-LT-042' -Width 280
    PdfText 'Inspector' -Bold
    PdfFormField 'inspector' -Width 280
    PdfText 'Inspection date (YYYY-MM-DD)' -Bold
    PdfFormField 'inspection-date' -Width 180

    PdfHeading 'Record the checks' -Level 2
    $checks = [ordered]@{
        'casing-checked'      = 'Casing and connectors checked'
        'operation-checked'   = 'Power-on and basic operation checked'
        'accessories-checked' = 'Accessories returned and recorded'
    }
    foreach ($check in $checks.GetEnumerator()) {
        PdfRow -Gap 8 {
            PdfColumn -Width 16 { PdfFormField $check.Key -Type CheckBox }
            PdfColumn { PdfParagraph $check.Value }
        }
    }
    PdfText 'Disposition' -Bold
    PdfFormField 'disposition' -Type Choice -Value 'Awaiting inspection' -Width 280 -Option @(
        'Awaiting inspection', 'Return to pool', 'Repair required', 'Retire from use')
    PdfText 'Follow-up note' -Bold
    PdfFormField 'follow-up' -Width 450 -Height 48
}

# Fill a copy of the same form, then keep a flattened record that can no longer be edited.
$answers = @{
    'inspector'           = 'Marta Nowak'
    'inspection-date'     = '2026-09-17'
    'casing-checked'      = 'Yes'
    'operation-checked'   = 'Yes'
    'accessories-checked' = 'Yes'
    'disposition'         = 'Return to pool'
    'follow-up'           = 'All accessories returned. Ready for the next booking.'
}
Set-OfficePdfFormField -Path .\equipment-inspection.pdf -OutputPath .\equipment-inspection-completed.pdf -Value $answers
Set-OfficePdfFormField -Path .\equipment-inspection.pdf -OutputPath .\equipment-inspection-record.pdf -Value $answers -Flatten
