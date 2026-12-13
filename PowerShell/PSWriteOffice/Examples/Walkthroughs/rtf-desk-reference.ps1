$fields = @(
    [pscustomobject]@{ Field = 'Request';     'Useful example' = 'SR-2048 / access question' }
    [pscustomobject]@{ Field = 'State';       'Useful example' = 'Waiting for the owning team' }
    [pscustomobject]@{ Field = 'Next action'; 'Useful example' = 'Confirm the supported access path' }
    [pscustomobject]@{ Field = 'Next update'; 'Useful example' = 'Thursday, 15:00 local time' }
)

# Lay the page out as a Word document, then deliver it as RTF for readers without Word.
New-OfficeWord -Path .\desk-reference.docx -Theme Modern {
    WordHeading 'Service desk handover' -Level 1
    WordParagraph 'Quick reference for the service desk'
    WordHeading 'Before you hand over' -Level 2
    WordParagraph 'Confirm the request identifier, the current owner and the next action. A handover is complete when the receiving team acknowledges it.'
    WordHeading 'Include these four fields' -Level 2
    WordTable $fields -Style GridTable1LightAccent1 -Layout AutoFitToWindow
    WordHeading 'Avoid' -Level 2
    WordList -Items 'Copying credentials or private message content', 'Assigning an action without an owner', 'Closing the record before the handover is acknowledged'
    WordHeading 'Use a clear final message' -Level 2
    WordParagraph 'Your request is with the access team. They will confirm the next step by Thursday at 15:00. Use the original request identifier if you need to follow up.'
}

Convert-OfficeDocument -Path .\desk-reference.docx -OutputPath .\desk-reference.rtf
