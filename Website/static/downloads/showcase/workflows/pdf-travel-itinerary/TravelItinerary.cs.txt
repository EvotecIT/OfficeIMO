using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Showcase.Workflows {
    /// <summary>Creates a travel handover with an itinerary, arrival instructions and clear time-zone labels.</summary>
    internal static class TravelItinerary {
        internal static void Create(string folder) {
            OfficeColor muted = OfficeTheme.Default.Palette.TextMuted;
            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
                .Title("Workshop travel itinerary")
                .Paragraph(p => p.AddText("Northwind · Copenhagen · 14–15 October 2026").FontSize(OfficeLength.Points(9)), color: muted)
                .PanelParagraph(p => { p.AddText("All times are local to Copenhagen (CEST).\n").Bold(); p.AddText("Check your booking and the transport information again on the morning you travel."); })
                .H2("Wednesday: arrival")
                .Table(new[] {
                    new[] { "Time", "Plan", "Location" },
                    new[] { "10:20", "Arrival and baggage collection", "Airport terminal" },
                    new[] { "11:30", "Transfer to workshop venue", "City centre" },
                    new[] { "13:00", "Working lunch and introductions", "Northwind workshop room" },
                    new[] { "14:00", "Service mapping workshop", "Northwind workshop room" }
                })
                .H2("Thursday: departure")
                .List(new[] { "09:00: review the agreed actions and owners.", "12:00: leave the venue with time for the airport transfer.", "15:10: return flight departs." })
                .H2("Arrival and changes")
                .Paragraph(p => p.AddText("Use the named event coordinator for venue changes. Keep booking references and personal contact details in the traveller's private copy."))
                .H2("Bring")
                .List(new[] { "Travel documents and confirmed bookings", "Workshop notes and laptop charger", "The agreed accessibility and dietary arrangements" })),
                new PdfCreateOptions { PageSetup = { Footer = { Show = true } } });
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "Workshop travel itinerary", Author = "OfficeIMO" });
            pdfWithInfo.Save(Path.Combine(folder, "example.pdf"));
        }
    }
}
