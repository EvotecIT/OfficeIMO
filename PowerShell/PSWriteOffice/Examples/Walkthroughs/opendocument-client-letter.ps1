$text = @{ Font = 'Carlito'; Size = 11 }
$heading = @{ Font = 'Carlito'; Size = 14; Color = '#17365D' }

New-OfficeOpenDocument -Path .\client-letter.odt -Kind Text {
    OpenDocumentParagraph 'NORTHWIND / CLIENT SERVICES' @text
    OpenDocumentParagraph '14 October 2026' @text
    OpenDocumentParagraph "Service owner`nCedar Workshop" @text

    OpenDocumentHeading 'Your service review appointment' -Level 1 -Font Carlito -Size 24 -Color '#17365D'
    OpenDocumentParagraph 'Dear service owner,' @text
    OpenDocumentParagraph 'Thank you for sharing the feedback from your team. We have arranged a review to agree which improvements to take forward and who will own each action.' @text

    OpenDocumentHeading 'The appointment' -Level 2 @heading
    OpenDocumentParagraph 'Thursday, 22 October 2026, 10:00-11:00 Copenhagen time (CEST). The meeting link is in your calendar invitation.' @text

    OpenDocumentHeading 'What to prepare' -Level 2 @heading
    OpenDocumentParagraph 'Please bring two recent request examples, the questions your team could not resolve and any accessibility arrangements we should make for the session.' @text

    OpenDocumentHeading 'What happens next' -Level 2 @heading
    OpenDocumentParagraph 'We will send a short action record within two working days. It will distinguish agreed actions from proposals that still need approval.' @text
    OpenDocumentParagraph 'To change the appointment, contact your named service coordinator through the usual channel.' @text
    OpenDocumentParagraph "Kind regards,`nMaya Ellis`nClient Services" @text
}
