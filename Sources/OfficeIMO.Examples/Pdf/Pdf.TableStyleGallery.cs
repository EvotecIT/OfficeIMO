using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class TableStyleGalleryPdf {
        public static void Example_Pdf_TableStyleGallery(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.TableStyleGallery.pdf");
            var rows = new[] {
                new[] { "Signal", "State", "Notes" },
                new[] { "Header", "Repeated", "The first row should stay readable without relying on a domain-specific preset." },
                new[] { "Flow", "Generic", "Borders, row separators and spacing distinguish each preset when viewed or printed." }
            };

            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Table Style Gallery", OfficeAlignment.Left)
                .Paragraph(p => p.AddText("Generic Word-style table names rendered by OfficeIMO.Pdf without invoice or report-specific behavior."))), new PdfCreateOptions {
                    PageSetup = {
                        Header = { Format = "OfficeIMO.Pdf Word-like table styles", Alignment = OfficeAlignment.Left, Show = true },
                        Footer = { Alignment = OfficeAlignment.Right, Show = true }
                    }
                });
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Table Style Gallery", Author = "OfficeIMO" });
            PdfDocument doc = pdfWithInfo;

            foreach (string styleName in PdfTableStyles.SupportedWordStyleNames) {
                PdfTableStyle style = PdfTableStyles.FromWordTableStyle(styleName);
                style.Caption = styleName;
                style.CaptionColor = OfficeColor.FromRgb(80, 90, 100);
                style.CaptionFontSize = OfficeLength.Points(8.5);
                style.CaptionSpacingAfter = OfficeLength.Points(4);
                style.SpacingBefore = OfficeLength.Points(6);
                style.SpacingAfter = OfficeLength.Points(6);
                style.ColumnWidthWeights = new List<double> { 76, 70, 300 };
                style.AutoFitColumns = false;
                style.Alignments = new List<OfficeAlignment> {
                    OfficeAlignment.Left,
                    OfficeAlignment.Center,
                    OfficeAlignment.Left
                };

                doc.Compose(pdf => pdf.Content(content => content.Table(rows, new PdfTableOptions { Alignment = OfficeAlignment.Left, Style = style })));
            }

            doc.Save(path);
            if (open) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
    }
}
