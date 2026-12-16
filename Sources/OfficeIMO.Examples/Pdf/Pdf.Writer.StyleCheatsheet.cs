using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class WriterStyleCheatsheet {
        public static void Example_Pdf_StyleCheatsheet(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.StyleCheatsheet.pdf");

            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Style Cheatsheet", OfficeAlignment.Left)
                .PanelParagraph(
                    p => p.AddText("A compact visual sample for rich text, color, underline, and alignment behavior."),
                    new PdfPanelStyle {
                        Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                        BorderColor = global::OfficeIMO.OfficeColor.FromRgb(183, 194, 207),
                        Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7))})
                .Paragraph(p => {
                    p.AddText("Normal ");
                    p.AddText("Bold ").Bold();
                    p.AddText("Italic ").Italic();
                    p.AddText("Bold").Bold();
                    p.AddText(" Italic ").Italic();
                    p.AddText("Underline ").Underline();
                })
                .Paragraph(p => {
                    p.AddText("Colors: ");
                    p.AddText("Red ").Color(global::OfficeIMO.OfficeColor.FromRgb(200,0,0));
                    p.AddText("Blue ").Color(global::OfficeIMO.OfficeColor.FromRgb(20,90,180));
                    p.AddText("Green").Color(global::OfficeIMO.OfficeColor.FromRgb(0,128,0));
                })
                .Paragraph(p => {
                    p.AddText("Combinations: ");
                    p.AddText("Bold ").Bold();
                    p.AddText("Italic ").Italic();
                    p.AddText("Underlined ").Underline();
                    p.AddText("Bold ").Bold();
                    p.AddText("Italic ").Italic();
                    p.AddText("Underlined ").Underline();
                })
                .Paragraph(p => {
                    p.AddText("Stateful toggles: ");
                    p.AddText("bold on ").Bold();
                    p.AddText("bold off ");
                    p.AddText("italic on ").Italic();
                    p.AddText("italic off ");
                    p.AddText("ul on ").Underline();
                    p.AddText("ul off");
                })
                .HorizontalRule(global::OfficeIMO.OfficeLength.Points(0.8), global::OfficeIMO.OfficeColor.FromRgb(183, 194, 207), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8))
                .Paragraph(p => p.AddText("Center aligned line"), OfficeAlignment.Center)
                .Paragraph(p => p.AddText("Right aligned line"), OfficeAlignment.Right)), new PdfCreateOptions {
                    PageSetup = {
                        Header = { Format = "OfficeIMO.Pdf style cheatsheet", Alignment = OfficeAlignment.Left, Show = true },
                        Footer = { Alignment = OfficeAlignment.Right, Show = true }
                    }
                });
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Style Cheatsheet", Author = "OfficeIMO" });
            var doc = pdfWithInfo;

            doc.Save(path);
            if (open) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
    }
}
