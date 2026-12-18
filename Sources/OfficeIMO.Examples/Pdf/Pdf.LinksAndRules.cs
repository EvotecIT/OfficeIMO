using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class LinksAndRules {
        public static void Example_Pdf_LinksAndRules(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.LinksAndRules.pdf");

            var rows = new[] {
                new[] { PdfTableCell.TextCell("Site"), PdfTableCell.TextCell("Label"), PdfTableCell.TextCell("Notes") },
                new[] { PdfTableCell.TextCell("OfficeIMO", "https://officeimo.com/"), PdfTableCell.TextCell("Homepage", "https://officeimo.com/"), PdfTableCell.TextCell("Docs", "https://officeimo.com/docs") },
                new[] { PdfTableCell.TextCell("GitHub", "https://github.com/EvotecIT/OfficeIMO"), PdfTableCell.TextCell("Repo", "https://github.com/EvotecIT/OfficeIMO"), PdfTableCell.TextCell("Issues", "https://github.com/EvotecIT/OfficeIMO/issues") }
            };

            var tableStyle = PdfTheme.FromOfficeTheme(OfficeTheme.Default).TableStyle!;
            tableStyle.CellPaddingLeft = OfficeLength.Points(6);
            tableStyle.CellPaddingRight = OfficeLength.Points(6);
            tableStyle.CellPaddingTop = OfficeLength.Points(5);
            tableStyle.CellPaddingBottom = OfficeLength.Points(5);
            tableStyle.CellPaddingTop = OfficeLength.Points(5);
            tableStyle.CellPaddingBottom = OfficeLength.Points(5);
            tableStyle.Caption = "Table 1. Linked resources";
            tableStyle.CaptionFontSize = OfficeLength.Points(8.5);
            tableStyle.CaptionSpacingAfter = OfficeLength.Points(5);
            tableStyle.SpacingBefore = OfficeLength.Points(6);
            tableStyle.SpacingAfter = OfficeLength.Points(12);

            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Links & Rules Demo", OfficeAlignment.Left, linkUri: "https://github.com/EvotecIT/OfficeIMO")
                .Paragraph(p => {
                    p.AddText("Visit ");
                    p.AddHyperlink("OfficeIMO GitHub", "https://github.com/EvotecIT/OfficeIMO", global::OfficeIMO.OfficeColor.FromRgb(20, 90, 180));
                    p.AddText(" and the ");
                    p.AddHyperlink("project website", "https://officeimo.com/", OfficeColor.FromRgb(20, 90, 180));
                    p.AddText(" for more details.");
                })
                .HorizontalRule(global::OfficeIMO.OfficeLength.Points(0.8), global::OfficeIMO.OfficeColor.FromRgb(183, 194, 207), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8))
                .Table(rows, new PdfTableOptions { Alignment = OfficeAlignment.Left, Style = tableStyle })
                .PanelParagraph(
                    p => {
                        p.AddText("You can also place links ");
                        p.AddHyperlink("inside panels", "https://officeimo.com/", OfficeColor.FromRgb(20, 90, 180));
                        p.AddText(".");
                    },
                    new PdfPanelStyle {
                        Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                        BorderColor = global::OfficeIMO.OfficeColor.FromRgb(183, 194, 207),
                        BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5),
                        Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7))})), new PdfCreateOptions {
                    PageSetup = {
                        Header = { Format = "OfficeIMO.Pdf links and rules", Alignment = OfficeAlignment.Left, Show = true },
                        Footer = { Alignment = OfficeAlignment.Right, Show = true }
                    }
                });
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Links and Rules", Author = "OfficeIMO" });
            pdfWithInfo.Save(path);

            if (open) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
    }
}
