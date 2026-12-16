$wednesday = @(
    [pscustomobject]@{ Time = '10:20'; Plan = 'Arrival and baggage collection';  Location = 'Airport terminal' }
    [pscustomobject]@{ Time = '11:30'; Plan = 'Transfer to workshop venue';      Location = 'City centre' }
    [pscustomobject]@{ Time = '13:00'; Plan = 'Working lunch and introductions'; Location = 'Northwind workshop room' }
    [pscustomobject]@{ Time = '14:00'; Plan = 'Service mapping workshop';        Location = 'Northwind workshop room' }
)

New-OfficePdf -Path .\travel-itinerary.pdf -Theme Modern {
    Set-OfficePdfDocumentProperty -Title 'Workshop travel itinerary'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'Workshop travel itinerary'
    PdfText 'Northwind · Copenhagen · 14–15 October 2026' -Size 9 -Color '#667085'
    PdfPanel {
        PdfText "All times are local to Copenhagen (CEST).`n" -Bold
        PdfText 'Check your booking and the transport information again on the morning you travel.'
    }

    PdfHeading 'Wednesday: arrival' -Level 2
    PdfTable $wednesday -TableStyle Report -ColumnWeight 1, 2.2, 1.8

    PdfHeading 'Thursday: departure' -Level 2
    PdfList -Items @(
        '09:00: review the agreed actions and owners.'
        '12:00: leave the venue with time for the airport transfer.'
        '15:10: return flight departs.'
    )

    PdfHeading 'Arrival and changes' -Level 2
    PdfParagraph "Use the named event coordinator for venue changes. Keep booking references and personal contact details in the traveller's private copy."

    PdfHeading 'Bring' -Level 2
    PdfList -Items 'Travel documents and confirmed bookings', 'Workshop notes and laptop charger', 'The agreed accessibility and dietary arrangements'
}
