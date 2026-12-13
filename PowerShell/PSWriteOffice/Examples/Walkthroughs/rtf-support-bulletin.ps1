$evidence = @(
    [pscustomobject]@{ Field = 'Request ID';      'Why it matters' = 'Finds the original service record' }
    [pscustomobject]@{ Field = 'Submission time'; 'Why it matters' = 'Matches the notification event' }
    [pscustomobject]@{ Field = 'Delivery result'; 'Why it matters' = 'Separates delay from rejection' }
)

# Lay the page out as a Word document, then deliver it as RTF for readers without Word.
New-OfficeWord -Path .\support-bulletin.docx -Theme Modern {
    WordHeading 'Delayed request notifications' -Level 1
    WordParagraph 'Support bulletin SB-014, 14 September 2026'
    WordHeading 'Recognize the symptom' -Level 2
    WordParagraph 'A request appears in the portal, but its email acknowledgement arrives later than expected. Check the request record before asking the user to submit it again.'
    WordHeading 'Check in this order' -Level 2
    WordList -Numbered -Items @(
        'Confirm the request identifier and submission time.'
        'Check whether the notification is queued, delivered or rejected.'
        'Record the delivery result and route unresolved cases to the messaging owner.'
    )
    WordHeading 'Record enough evidence' -Level 2
    WordTable $evidence -Style GridTable1LightAccent1 -Layout AutoFitToWindow
    WordHeading 'Close the loop' -Level 2
    WordParagraph 'Tell the user whether the request was received and when to expect the next update. Avoid including personal message content in the support record.'
}

Convert-OfficeDocument -Path .\support-bulletin.docx -OutputPath .\support-bulletin.rtf
