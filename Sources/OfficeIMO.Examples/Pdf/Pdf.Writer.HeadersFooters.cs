using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class WriterHeadersFooters {
        public static void Example_Pdf_PageNumbers(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.WithPageNumbers.pdf");
            var options = new PdfCreateOptions {
                PageSetup = {
                    Header = { Format = "OfficeIMO.Pdf headers and footers", Alignment = OfficeAlignment.Left, Offset = global::OfficeIMO.OfficeLength.Points(18), Show = true },
                    Footer = { Alignment = OfficeAlignment.Center, Show = true }
                }
            };

            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Headers and page numbers", OfficeAlignment.Left)
                .Paragraph(p => p.AddText("The first page includes a header and the total page count."))
                .PanelParagraph(
                    p => p.AddText("A page break starts a new section while retaining the document header and footer."),
                    new PdfPanelStyle {
                        Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                        BorderColor = global::OfficeIMO.OfficeColor.FromRgb(183, 194, 207),
                        Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7))})
                .PageBreak()
                .H2("Continuation Page", OfficeAlignment.Left)
                .Paragraph(p => p.AddText("Page numbers stay correct after an explicit page break."))
                .Paragraph(p => p.AddText("Right-aligned continuation note."), OfficeAlignment.Right, OfficeColor.FromRgb(80, 80, 80))), options);
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Headers and Footers", Author = "OfficeIMO" });
            pdfWithInfo.Save(path);
            if (open) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
    }
}
