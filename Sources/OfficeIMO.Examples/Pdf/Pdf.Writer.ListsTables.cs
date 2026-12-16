using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class WriterListsTables {
        public static void Example_Pdf_BulletsAndTable(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.ListsTables.pdf");
            var rows = new[] {
                new [] { "Item", "Qty", "Unit", "Total", "Notes" },
                new [] { "Monitoring seats", "25", "$4.50", "$112.50", "Monthly report-ready subscription line." },
                new [] { "Security review", "1", "$250.00", "$250.00", "Includes a short executive summary and remediation list." },
                new [] { "Documentation pack", "3", "$35.00", "$105.00", "Generated attachments for the monthly report." },
                new [] { "Total", "", "", "$467.50", "Ready for approval." }
            };

            var style = PdfTheme.FromOfficeTheme(OfficeTheme.Default).TableStyle!;
            style.CellPaddingLeft = OfficeLength.Points(6);
            style.CellPaddingRight = OfficeLength.Points(6);
            style.CellPaddingTop = OfficeLength.Points(5);
            style.CellPaddingBottom = OfficeLength.Points(5);
            style.CellPaddingTop = OfficeLength.Points(5);
            style.CellPaddingBottom = OfficeLength.Points(5);
            style.HeaderRowCount = 1;
            style.FooterRowCount = 1;
            style.Caption = "Table 1. Example line items";
            style.CaptionFontSize = OfficeLength.Points(8.5);
            style.CaptionSpacingAfter = OfficeLength.Points(5);
            style.SpacingBefore = OfficeLength.Points(6);
            style.SpacingAfter = OfficeLength.Points(14);
            style.RightAlignNumeric = true;
            style.Alignments = new List<OfficeAlignment> {
                    OfficeAlignment.Left,
                    OfficeAlignment.Right,
                    OfficeAlignment.Right,
                    OfficeAlignment.Right,
                    OfficeAlignment.Left
                };
            style.ColumnWidthWeights = new List<double> { 110, 38, 58, 68, 170 };
            style.AutoFitColumns = false;

            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Lists and Tables", OfficeAlignment.Left)
                .Paragraph(p => p.AddText("A compact report sample for list rhythm, numeric alignment, footer rows, and wrapped table notes."))
                .List(new[] {
                    "Report-friendly list spacing",
                    "Right-aligned quantities and amounts",
                    "Footer row that remains visually distinct"
                }, OfficeAlignment.Left, global::OfficeIMO.OfficeColor.FromRgb(55, 65, 81))
                .NumberedList(new[] {
                    "Collect line items.",
                    "Render the table with stable column widths.",
                    "Review the saved PDF before sharing it."
                }, OfficeAlignment.Left, OfficeColor.FromRgb(55, 65, 81))
                .Table(rows, new PdfTableOptions { Alignment = OfficeAlignment.Left, Style = style })
                .Paragraph(p => p.AddText("End of lists and tables sample."), OfficeAlignment.Right, OfficeColor.FromRgb(80, 80, 80))), new PdfCreateOptions {
                    PageSetup = {
                        Header = { Format = "OfficeIMO.Pdf lists and tables", Alignment = OfficeAlignment.Left, Show = true },
                        Footer = { Alignment = OfficeAlignment.Right, Show = true }
                    }
                });
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Lists and Tables", Author = "OfficeIMO" });
            pdfWithInfo.Save(path);
            if (open) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
    }
}
