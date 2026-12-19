using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class ShowcaseManipulationPdf {
        public static void Example_Pdf_ShowcaseManipulation(string folderPath, bool open = false) {
            string sourceAPath = Path.Combine(folderPath, "Pdf.Showcase.Manipulation.SourceA.pdf");
            string sourceBPath = Path.Combine(folderPath, "Pdf.Showcase.Manipulation.SourceB.pdf");
            string mergedPath = Path.Combine(folderPath, "Pdf.Showcase.Manipulation.Merged.pdf");
            string extractedPath = Path.Combine(folderPath, "Pdf.Showcase.Manipulation.ExtractedPage2.pdf");
            string stampedPath = Path.Combine(folderPath, "Pdf.Showcase.Manipulation.Stamped.pdf");
            string extractedTextPath = Path.Combine(folderPath, "Pdf.Showcase.Manipulation.ExtractedText.txt");

            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Source A", OfficeAlignment.Left)
                .Paragraph(p => p.AddText("This page is created first, then merged with Source B through the fluent PdfDocument API."))
                .Table(new[] {
                    new[] { "Capability", "Status", "Notes" },
                    new[] { "Create", "Ready", "Dependency-free writer surface" },
                    new[] { "Inspect", "Ready", "Metadata, pages, links, outlines, blockers" },
                    new[] { "Extract", "Ready", "Page ranges and reordered pages" }
                }, new PdfTableOptions { Style = UtilityTableStyle() })
                .PageBreak()
                .H1("Source A \u2013 details", OfficeAlignment.Left)
                .PanelParagraph(
                    p => { p.AddText("Page two is extracted later. ").Bold(); p.AddText("This proves the example is not just visual; it also exercises read/rewrite operations."); },
                    new PdfPanelStyle {
                        Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                        BorderColor = global::OfficeIMO.OfficeColor.FromRgb(148, 163, 184),
                        BorderWidth = global::OfficeIMO.OfficeLength.Points(0.7),
                        Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8))})), StandardOptions("OfficeIMO.Pdf manipulation source A"));
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Manipulation Source A", Author = "OfficeIMO" });
            pdfWithInfo.Save(sourceAPath);

            PdfDocument pdfWithInfo3 = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Source B", OfficeAlignment.Left)
                .Paragraph(p => p.AddText("A second input document is merged into the final pack, then a stamp is applied to the combined output."))
                .List(new[] {
                    "Merge reads source pages and rewrites a new document.",
                    "Stamp adds a content stream to selected pages.",
                    "Text extraction writes a sidecar text file for PowerShell-friendly workflows."
                })
                .Table(new[] {
                    new[] { "Operation", "Output" },
                    new[] { "MergeWith", Path.GetFileName(mergedPath) },
                    new[] { "Pages.Extract", Path.GetFileName(extractedPath) },
                    new[] { "Stamp.Text", Path.GetFileName(stampedPath) },
                    new[] { "Read.Text", Path.GetFileName(extractedTextPath) }
                }, new PdfTableOptions { Style = UtilityTableStyle() })), StandardOptions("OfficeIMO.Pdf manipulation source B"));
            pdfWithInfo3.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Manipulation Source B", Author = "OfficeIMO" });
            pdfWithInfo3.Save(sourceBPath);

            PdfDocument merged = PdfDocument.Load(sourceAPath);
            merged.Append(sourceBPath);
            merged.Save(mergedPath);
            merged.Pages.Extract(OfficePageSelector.FromRange(2, 2))
                .Save(extractedPath);
            // The sources carry no page numbers; the merged pack is numbered once, after the merge,
            // right-aligned on the right margin like the footers of the other examples.
            PdfDocument stamped = merged;
            int pageCount = merged.Pages.Count;
            var pageGeometry = new PdfCreateOptions();
            for (int page = 1; page <= pageCount; page++) {
                stamped.Stamp.Text(
                    "OfficeIMO.Pdf examples \u00B7 Page " + page + " of " + pageCount,
                    new PdfTextStampOptions {
                        TargetPages = OfficePageSelector.From(page),
                        X = pageGeometry.PageSetup.Size.Width - pageGeometry.PageSetup.Margins.Right,
                        Y = OfficeLength.Points(36),
                        Alignment = OfficeAlignment.Right,
                        Font = PdfStandardFont.Helvetica,
                        FontSize = OfficeLength.Points(8.5),
                        Color = OfficeTheme.Default.Palette.TextMuted
                    });
            }
            stamped.Save(stampedPath);
            File.WriteAllText(extractedTextPath, stamped.Read().Text);

            if (open) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = stampedPath, UseShellExecute = true });
            }
        }

        private static PdfCreateOptions StandardOptions(string header) {
            return new PdfCreateOptions {
                PageSetup = { Header = { Format = header, Alignment = OfficeAlignment.Left, Show = true } },
                CreateOutlineFromHeadings = true
            };
        }

        private static PdfTableStyle UtilityTableStyle() {
            var style = PdfTheme.FromOfficeTheme(OfficeTheme.Default).TableStyle!;
            style.CellPaddingLeft = OfficeLength.Points(7);
            style.CellPaddingRight = OfficeLength.Points(7);
            style.CellPaddingTop = OfficeLength.Points(5);
            style.CellPaddingBottom = OfficeLength.Points(5);
            style.CellPaddingTop = OfficeLength.Points(5);
            style.CellPaddingBottom = OfficeLength.Points(5);
            style.FontSize = OfficeLength.Points(9.5);
            style.LineHeight = 1.18;
            style.AutoFitColumns = true;
            return style;
        }
    }
}
