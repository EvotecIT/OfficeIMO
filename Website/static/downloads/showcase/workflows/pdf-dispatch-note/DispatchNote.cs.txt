using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a dispatch note with shipment details, item rows, and delivery instructions.</summary>
internal static class DispatchNote {
    internal static void Create(string folder) {
        OfficeColor muted = OfficeTheme.Default.Palette.TextMuted;
        string[][] items = {
            new[] { "Item", "Reference", "Quantity", "Package" },
            new[] { "Laptop workstation", "NW-LT-14", "8", "Cartons 1–4" },
            new[] { "USB-C docking station", "NW-DK-02", "8", "Carton 5" },
            new[] { "27-inch monitor", "NW-MN-27", "8", "Cartons 6–13" }
        };
        PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
            .Title("Dispatch note")
            .Paragraph(p => { p.AddText("DN-2026-0418").Bold(); p.AddText(" · Northwind equipment services"); })
            .H2("Deliver to")
            .Paragraph(p => p.AddText("Northwind Delivery Centre\nReceiving desk, Building B\nScheduled delivery: 18 September 2026"))
            .Table(items)
            .PanelParagraph(p => {
                p.AddText("Receiving instructions\n").Bold();
                p.AddText(
                "Check all 13 cartons against this note. Record visible damage before accepting the shipment.");
            })
            .H2("Receipt")
            .Row(row => row.Gap(OfficeLength.Points(24))
                .RelativeColumn(column => column.Spacer(OfficeLength.Points(28)).HorizontalRule(OfficeLength.Points(0.75), muted, OfficeLength.Points(0), OfficeLength.Points(3)).Paragraph(p => p.AddText("Received by"), color: muted), 2)
                .RelativeColumn(column => column.Spacer(OfficeLength.Points(28)).HorizontalRule(OfficeLength.Points(0.75), muted, OfficeLength.Points(0), OfficeLength.Points(3)).Paragraph(p => p.AddText("Date"), color: muted), 1))
            .Paragraph(p => p.AddText("Northwind Equipment Services · dispatch@northwind.example · +45 00 00 00 00").FontSize(OfficeLength.Points(9)), color: muted)),
            new PdfCreateOptions { PageSetup = { Footer = { Show = true } } });
        pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "Dispatch note DN-2026-0418", Author = "OfficeIMO" });
        pdfWithInfo.Save(Path.Combine(folder, "example.pdf"));
    }
}
