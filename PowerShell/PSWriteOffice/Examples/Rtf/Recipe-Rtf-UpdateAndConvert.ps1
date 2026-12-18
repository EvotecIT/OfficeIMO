$source = '.\Service-Note.rtf'
$updated = '.\Service-Note-Updated.rtf'
$markdown = '.\Service-Note.md'

New-OfficeRtf -Path $source { RtfParagraph 'Service: Identity'; RtfParagraph 'Status: Draft' }
Copy-Item -LiteralPath $source -Destination $updated
Open-OfficeRtf -Path $updated {
    Update-OfficeRtfText -Pattern 'Draft' -Replacement 'Approved' -SimpleMatch | Out-Null
    RtfParagraph 'Reviewed by Platform'
}
Convert-OfficeDocument -To Markdown -Path $updated -OutputPath $markdown
