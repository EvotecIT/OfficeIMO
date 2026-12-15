using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class WriterDebugTables {
        public static void Example_Pdf_TableDebug(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.TableDebug.pdf");

            var rows = new[] {
                new [] { "Item", "Qty", "Cost" },
                new [] { "Pencils", "3", "$1.20" },
                new [] { "Notebooks", "2", "$4.00" },
                new [] { "Folders", "5", "$2.50" },
                new [] { "Markers", "8", "$6.40" },
            };

            var debug = new PdfDebugOptions {
                ShowContentArea = true,
                ShowTableBaselines = true,
                ShowTableRowBoxes = true,
                ShowTableColumnGuides = true
            };

            var opts = new PdfCreateOptions { Debug = debug };

            var styleBase = new PdfTableStyle {
                HeaderFill = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9D, 0.9D, 0.9D),
                BorderColor = global::OfficeIMO.OfficeColor.FromRgb(210,210,210),
                BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5),
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(13.5), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(13.5)
            };

            PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Table Debug — Offset -1.0", OfficeAlignment.Left)
                .Table(rows, new PdfTableOptions { Alignment = OfficeAlignment.Left, Style = new PdfTableStyle {
                    HeaderFill = styleBase.HeaderFill,
                    BorderColor = styleBase.BorderColor,
                    BorderWidth = styleBase.BorderWidth,
                    CellPaddingLeft = styleBase.CellPaddingLeft, CellPaddingRight = styleBase.CellPaddingRight,
                    CellPaddingTop = styleBase.CellPaddingTop, CellPaddingBottom = styleBase.CellPaddingBottom,
                    RowBaselineOffset = global::OfficeIMO.OfficeLength.Points(-1.0)
                } })
                .Spacer(global::OfficeIMO.OfficeLength.Points(14))
                .H1("Table Debug — Offset 0.0", OfficeAlignment.Left)
                .Table(rows, new PdfTableOptions { Alignment = OfficeAlignment.Left, Style = new PdfTableStyle {
                    HeaderFill = styleBase.HeaderFill,
                    BorderColor = styleBase.BorderColor,
                    BorderWidth = styleBase.BorderWidth,
                    CellPaddingLeft = styleBase.CellPaddingLeft, CellPaddingRight = styleBase.CellPaddingRight,
                    CellPaddingTop = styleBase.CellPaddingTop, CellPaddingBottom = styleBase.CellPaddingBottom,
                    RowBaselineOffset = global::OfficeIMO.OfficeLength.Points(0.0)
                } })
                .Spacer(global::OfficeIMO.OfficeLength.Points(14))
                .H1("Table Debug — Offset +1.0", OfficeAlignment.Left)
                .Table(rows, new PdfTableOptions { Alignment = OfficeAlignment.Left, Style = new PdfTableStyle {
                    HeaderFill = styleBase.HeaderFill,
                    BorderColor = styleBase.BorderColor,
                    BorderWidth = styleBase.BorderWidth,
                    CellPaddingLeft = styleBase.CellPaddingLeft, CellPaddingRight = styleBase.CellPaddingRight,
                    CellPaddingTop = styleBase.CellPaddingTop, CellPaddingBottom = styleBase.CellPaddingBottom,
                    RowBaselineOffset = global::OfficeIMO.OfficeLength.Points(1.0)
                } })), opts)
                .Save(path);

            if (open) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
    }
}

