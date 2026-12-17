using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class WriterStyledRuns {
        public static void Example_Pdf_StyledRuns(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.StyledRuns.pdf");
            var options = new PdfCreateOptions {
                PageSetup = {
                    Header = { Format = "OfficeIMO.Pdf styled runs", Alignment = OfficeAlignment.Left, Show = true },
                    Footer = { Alignment = OfficeAlignment.Right, Show = true }
                }
            };

            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Styled Runs", OfficeAlignment.Left)
                .Paragraph(p => p.AddText("A compact visual sample for inline font style, color, underline, strike-through, and stateful run toggles."))
                .PanelParagraph(
                    p => {
                        p.AddText("Inline styles").Bold();
                        p.AddText(" remain readable in ordinary business reports.");
                    },
                    new PdfPanelStyle {
                        Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                        BorderColor = global::OfficeIMO.OfficeColor.FromRgb(183, 194, 207),
                        Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7))})
                .Paragraph(p => {
                    p.AddText("You can mix ");
                    p.AddText("bold ").Bold();
                    p.AddText("italic ").Italic();
                    p.AddText("bold italic ").Bold().Italic();
                    p.AddText("underlined ").Underline();
                    p.AddText("obsolete ").Strikethrough();
                    p.AddText("and ").Color(global::OfficeIMO.OfficeColor.FromRgb(80, 80, 80));
                    p.AddText("colors.").Color(global::OfficeIMO.OfficeColor.FromRgb(8, 28, 120));
                },
                    style: new PdfParagraphStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(14) })
                .Paragraph(p => {
                    p.AddText("Underline respects color: ");
                    p.AddText("red").Underline().Color(global::OfficeIMO.OfficeColor.FromRgb(200, 0, 0));
                    p.AddText(", ");
                    p.AddText("blue").Underline().Color(global::OfficeIMO.OfficeColor.FromRgb(20, 90, 180));
                    p.AddText(", and ");
                    p.AddText("green").Underline().Color(global::OfficeIMO.OfficeColor.FromRgb(0, 128, 0));
                    p.AddText(".");
                })
                .Paragraph(p => {
                    p.AddText("Decoration variants: ");
                    p.AddText("double").UnderlineStyle(OfficeIMO.OfficeTextDecorationStyle.Double);
                    p.AddText(", ");
                    p.AddText("dotted").UnderlineStyle(OfficeIMO.OfficeTextDecorationStyle.Dotted);
                    p.AddText(", ");
                    p.AddText("wavy strike").StrikethroughStyle(OfficeIMO.OfficeTextDecorationStyle.Wavy);
                    p.AddText("; H");
                    p.AddText("2").Subscript();
                    p.AddText("O and x");
                    p.AddText("2").Superscript();
                    p.AddText(".");
                })
                .Paragraph(p => p.AddRuns(new[] {
                    new PdfTextRun("stored casing", bold: true, color: global::OfficeIMO.OfficeColor.FromRgb(112, 48, 160))
                        .WithTextCase(OfficeIMO.Drawing.OfficeTextCase.TitleCase)
                }))
                .Paragraph(p => {
                    p.AddText("Stateful color toggles: ");
                    p.AddText("critical ").Color(global::OfficeIMO.OfficeColor.FromRgb(185, 28, 28));
                    p.AddText("informational ").Color(global::OfficeIMO.OfficeColor.FromRgb(20, 90, 180));
                    p.AddText("healthy ").Color(global::OfficeIMO.OfficeColor.FromRgb(22, 101, 52));
                    p.AddText("normal.").Color(global::OfficeIMO.OfficeColor.FromRgb(31, 41, 55));
                })
                .Paragraph(p => p.AddText("End of styled runs sample."), OfficeAlignment.Right, global::OfficeIMO.OfficeColor.FromRgb(80, 80, 80))), options);
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Styled Runs", Author = "OfficeIMO" });
            var doc = pdfWithInfo;
            doc.Save(path);
            if (open) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
    }
}
