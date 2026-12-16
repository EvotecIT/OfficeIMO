using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class RowColumnsPdf {
        public static void Example_Pdf_RowColumns(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.RowColumns.pdf");

            var options = new PdfCreateOptions {
                PageSetup = {
                    Header = { Format = "OfficeIMO.Pdf row columns", Alignment = OfficeAlignment.Left, Show = true },
                    Footer = { Alignment = OfficeAlignment.Right, Show = true }
                }
            };

            PdfDocument pdfWithInfo = PdfDocument.Create(document => {
                    document.Page(page => {
                        page.Content(content => {
                            content.Column(column => {
                                column.Item().H1("Row Columns");
                                column.Item().Paragraph(p => p.AddText("A compact visual gate for explicit fixed, content-sized, and relative columns with first-class gutters."));
                            });
                            content.Row(row => {
                                row.Gap(global::OfficeIMO.OfficeLength.Points(18));
                                row.FixedColumn(global::OfficeIMO.OfficeLength.Points(112), column => column
                                    .H2("Status")
                                    .Paragraph(p => p.AddText("The left column carries operational copy with comfortable wrapping, spacing, and no collision with the neighboring column."))
                                    .List(new[] {
                                        "Gutters are first-class layout state.",
                                        "List markers stay inside the column frame."
                                    }, color: global::OfficeIMO.OfficeColor.FromRgb(55, 65, 81))
                                    .PanelParagraph(
                                        p => { p.AddText("Callout: ").Bold(); p.AddText("column panels can hold emphasis without leaving the row flow."); },
                                        new PdfPanelStyle {
                                            Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                                            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(183, 194, 207),
                                            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(5)),
                                            KeepTogether = true
                                        })
                                    .RoundedRectangle(global::OfficeIMO.OfficeLength.Points(96), global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(2.5), strokeColor: global::OfficeIMO.OfficeColor.FromRgb(22, 101, 52), strokeWidth: global::OfficeIMO.OfficeLength.Points(0), fillColor: global::OfficeIMO.OfficeColor.FromRgb(22, 163, 74), spacingBefore: global::OfficeIMO.OfficeLength.Points(8), spacingAfter: global::OfficeIMO.OfficeLength.Points(8))
                                    .Paragraph(p => {
                                        p.AddText("Ready: ").Bold();
                                        p.AddText("row gutters are part of the composition model instead of caller-managed whitespace.");
                                    }));
                                row.AutoColumn(column => column
                                    .H2("Owner")
                                    .Paragraph("Operations"), maximum: global::OfficeIMO.OfficeLength.Points(82));
                                row.RelativeColumn(column => column
                                    .H2("Next")
                                    .Paragraph(p => p.AddText("The right column uses the same page flow but starts after an explicit gutter, giving report layouts a professional reading rhythm."))
                                    .NumberedList(new[] {
                                        "Compose column content.",
                                        "Render each list item independently.",
                                        "Compare the raster baseline."
                                    }, color: global::OfficeIMO.OfficeColor.FromRgb(55, 65, 81))
                                    .Table(new[] {
                                        new[] { "Metric", "Value" },
                                        new[] { "Sizing", "Relative" },
                                        new[] { "Panels", "Yes" }
                                    }, new PdfTableOptions { Style = CreateTableStyle() })
                                    .HorizontalRule(OfficeLength.Points(0.8), OfficeColor.FromRgb(183, 194, 207), OfficeLength.Points(8), OfficeLength.Points(8))
                                    .Paragraph(p => {
                                        p.AddText("Review: ").Bold();
                                        p.AddText("columns keep long notes readable without placing them over neighboring content.");
                                    }));
                            });
                            content.Column(column => {
                                column.Item().Paragraph(p => p.AddText("End of row column sample."), OfficeAlignment.Right, global::OfficeIMO.OfficeColor.FromRgb(80, 80, 80));
                            });
                        });
                    });
                }, options);
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf Row Columns", Author = "OfficeIMO" });
            pdfWithInfo.Save(path);

            if (open) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
        }

        private static PdfTableStyle CreateTableStyle() {
            var style = PdfTheme.FromOfficeTheme(OfficeTheme.Default).TableStyle!;
            style.CellPaddingLeft = OfficeLength.Points(4);
            style.CellPaddingRight = OfficeLength.Points(4);
            style.CellPaddingTop = OfficeLength.Points(3);
            style.CellPaddingBottom = OfficeLength.Points(3);
            style.CellPaddingTop = OfficeLength.Points(3);
            style.CellPaddingBottom = OfficeLength.Points(3);
            style.HeaderRowCount = 1;
            style.RightAlignNumeric = false;
            style.SpacingBefore = OfficeLength.Points(7);
            style.SpacingAfter = OfficeLength.Points(7);
            style.Alignments = new System.Collections.Generic.List<OfficeAlignment> { OfficeAlignment.Left, OfficeAlignment.Right };
            style.ColumnWidthWeights = new System.Collections.Generic.List<double> { 1.2, 0.8 };
            return style;
        }
    }
}
