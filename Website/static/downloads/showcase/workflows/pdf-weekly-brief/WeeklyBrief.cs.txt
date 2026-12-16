using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Combines a decision panel, concise narrative, and action table in a weekly PDF brief.</summary>
internal static class WeeklyBrief {
    internal static void Create(string folder) {
        OfficeTheme theme = OfficeTheme.Default;
        OfficeColor muted = theme.Palette.TextMuted;
        OfficeColor warning = theme.Palette.Warning;
        string fonts = Path.Combine(AppContext.BaseDirectory, "Assets", "Fonts");
        var options = new PdfCreateOptions { PageSetup = { Footer = { Show = true } } }
            .FontFamily(new PdfEmbeddedFontFamily("Carlito",
                File.ReadAllBytes(Path.Combine(fonts, "Carlito-Regular.ttf")),
                File.ReadAllBytes(Path.Combine(fonts, "Carlito-Bold.ttf"))))
            .PdfUa(PdfComplianceProfile.PdfUa1);
        PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
            .Title("The week in delivery")
            .Paragraph(p => p.AddText("Northwind · Week 38 · 2026").FontSize(OfficeLength.Points(theme.TypeScale.Caption.ToPoints())), color: muted)
            .PanelParagraph(p => {
                p.AddText("Decision for this week\n").Bold();
                p.AddText(
                "Approve the second pilot group after the recovery exercise is complete.");
            })
            .H2("Progress")
            .List(new[] {
                "The first pilot group completed 48 requests.",
                "The team reduced the oldest queue from 16 items to 5.",
                "The receiving team completed its first supported handover."
            })
            .H2("Watch closely")
            .Paragraph(p => { p.AddText("At risk: ").Bold().Color(warning); p.AddText("two access issues remain open. Keep a named escalation contact available during the next pilot session."); })
            .H2("Next actions")
            .Table(new[] {
                new[] { "Action", "Owner", "Due" },
                new[] { "Complete recovery exercise", "Operations", "Tuesday" },
                new[] { "Close access issues", "Engineering", "Wednesday" },
                new[] { "Review pilot expansion", "Product", "Friday" }
            })
            .Paragraph(p => p.AddText("Next brief: Friday 25 September. Send updates to the delivery lead by Thursday noon.").FontSize(OfficeLength.Points(theme.TypeScale.Caption.ToPoints())), color: muted)),
            options);
        pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "The week in delivery", Author = "OfficeIMO" });
        pdfWithInfo.Save(Path.Combine(folder, "example.pdf"));
    }
}
