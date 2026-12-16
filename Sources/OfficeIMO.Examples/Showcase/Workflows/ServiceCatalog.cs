using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Uses relative columns to present three service offerings in a single PDF.</summary>
internal static class ServiceCatalog {
    internal static void Create(string folder) {
        OfficeThemePalette palette = OfficeTheme.Default.Palette;
        OfficeColor muted = palette.TextMuted;
        PdfPanelStyle Note(OfficeColor accent) => new PdfPanelStyle {
            Background = palette.Background, BorderColor = accent,
            BorderWidth = OfficeLength.Points(0.75), Padding = new global::OfficeIMO.OfficeInsets(OfficeLength.Points(10), OfficeLength.Points(8), OfficeLength.Points(10), OfficeLength.Points(8))};
        PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => {
            content.Title("Choose the support you need");
            content.Paragraph(p => p.AddText("Northwind \u00B7 Service catalog").FontSize(OfficeLength.Points(9)), color: muted);
            content.Subtitle("Three support packages, each with its scope and handover agreed before work starts.");
            // The offerings and their notes sit in two rows, so the three notes start on one line
            // even when the lists above them differ in length.
            content.Row(row => {
                row.Gap(global::OfficeIMO.OfficeLength.Points(18));
                row.RelativeColumn(column => column
                    .H2("Essentials")
                    .Paragraph(p => p.AddText("Keep the service running.").Bold())
                    .List(new[] { "Named support contact", "Monthly health summary", "Documented escalation path" }));
                row.RelativeColumn(column => column
                    .H2("Improvement")
                    .Paragraph(p => p.AddText("Reduce repeated problems.").Bold())
                    .List(new[] { "Everything in Essentials", "Quarterly backlog review", "One improvement workshop" }));
                row.RelativeColumn(column => column
                    .H2("Transition")
                    .Paragraph(p => p.AddText("Prepare a confident handover.").Bold())
                    .List(new[] { "Readiness assessment", "Recovery walkthrough", "Receiving-team training" }));
            });
            content.Row(row => {
                row.Gap(OfficeLength.Points(18));
                row.RelativeColumn(column => column
                    .PanelParagraph(p => p.AddText("Best for a stable service with a small support queue."), Note(palette.Accent1)));
                row.RelativeColumn(column => column
                    .PanelParagraph(p => p.AddText("Best for a service with recurring issues and a clear owner."), Note(palette.Accent3)));
                row.RelativeColumn(column => column
                    .PanelParagraph(p => p.AddText("Best for a new service moving into regular operations."), Note(palette.Accent2)));
            });
            content.H2("Before choosing");
            content.Paragraph(p => p.AddText("Confirm the service owner, support hours, and expected response process. Your account lead prepares a written offer from these choices."));
        }), new PdfCreateOptions { DefaultFontSize = OfficeLength.Points(10), PageSetup = { Footer = { Show = true } } });
        pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "Northwind service catalog", Author = "OfficeIMO" });
        pdfWithInfo.Save(Path.Combine(folder, "example.pdf"));
    }
}
