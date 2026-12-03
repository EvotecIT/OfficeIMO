using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Layout_setters_write_the_worksheet_part_at_the_document_save_only() {
            string path = Path.Combine(_directoryWithFiles, "LayoutPartSaves.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Report");
                for (int row = 1; row <= 40; row++) {
                    sheet.Cell(row, 1).SetValue("Row " + row);
                    sheet.Cell(row, 2).SetValue(row);
                }
                Func<int> saves = TrackPartSaves(sheet.WorksheetPart);

                for (int row = 2; row <= 40; row++) sheet.SetRowHeight(row, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(30)));
                sheet.SetRowHidden(40, true);
                sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(32));
                sheet.SetColumnHidden(3, true);
                sheet.SetColumnWidths(new Dictionary<int, ExcelColumnWidth> { [2] = ExcelColumnWidth.Characters(14) });
                sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
                sheet.PageSetup.PaperSize = ExcelPaperSize.A4;
                sheet.PageSetup.SetMargins(ExcelMarginPreset.Narrow);
                sheet.PageSetup.FitToWidth = 1; sheet.PageSetup.FitToHeight = 0;
                sheet.View.ShowGridlines = false;
                sheet.View.ShowRowColumnHeadings = false;
                sheet.View.ShowZeros = false;
                sheet.View.RightToLeft = true;
                sheet.SetTabColor(global::OfficeIMO.OfficeColor.Parse("FF0000"));

                Assert.Equal(0, saves());
                document.Save();
            }

            using SpreadsheetDocument package = SpreadsheetDocument.Open(path, false);
            Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            Row[] rows = worksheet.GetFirstChild<SheetData>()!.Elements<Row>().ToArray();
            Assert.Equal(Enumerable.Range(1, 40).Select(index => (uint)index), rows.Select(row => row.RowIndex!.Value));
            Assert.All(rows.Skip(1), row => Assert.Equal(30D, row.Height!.Value));
            Assert.True(rows[39].Hidden!.Value);
            Column[] columns = worksheet.GetFirstChild<Columns>()!.Elements<Column>().ToArray();
            Assert.Equal(32D, columns.Single(column => column.Min!.Value == 1).Width!.Value);
            Assert.Equal(14D, columns.Single(column => column.Min!.Value == 2).Width!.Value);
            Assert.True(columns.Single(column => column.Min!.Value == 3).Hidden!.Value);
            PageSetup pageSetup = worksheet.GetFirstChild<PageSetup>()!;
            Assert.Equal(OrientationValues.Landscape, pageSetup.Orientation!.Value);
            Assert.Equal(1U, pageSetup.FitToWidth!.Value);
            Assert.Equal(0.25D, worksheet.GetFirstChild<PageMargins>()!.Left!.Value);
            SheetView view = worksheet.GetFirstChild<SheetViews>()!.Elements<SheetView>().Single();
            Assert.False(view.ShowGridLines!.Value);
            Assert.False(view.ShowRowColHeaders!.Value);
            Assert.False(view.ShowZeros!.Value);
            Assert.True(view.RightToLeft!.Value);
            Assert.Equal("FFFF0000", worksheet.GetFirstChild<SheetProperties>()!.TabColor!.Rgb!.Value);
        }

        [Fact]
        public void Set_row_height_keeps_rows_in_order_for_any_access_pattern() {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create(stream)) {
                ExcelSheet sheet = document.AddSheet("Rows");
                foreach (int row in new[] { 2, 5, 9 }) sheet.Cell(row, 1).SetValue("Row " + row);
                foreach (int row in new[] { 10, 3, 7, 1, 9, 4, 12, 6 }) sheet.SetRowHeight(row, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(20 + row)));
                sheet.InsertRows(4, 2);
                foreach (int row in new[] { 4, 15, 8 }) sheet.SetRowHeight(row, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(50 + row)));
                document.Save(stream);
            }

            // Rows 4 and below moved down by two when the rows were inserted; rows 4, 8 and 15 were then set again.
            var expected = new Dictionary<uint, double> {
                [1] = 21, [3] = 23, [4] = 54, [6] = 24, [8] = 58, [9] = 27, [11] = 29, [12] = 30, [14] = 32, [15] = 65
            };
            stream.Position = 0;
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false)) {
                Row[] rows = package.WorkbookPart!.WorksheetParts.Single().Worksheet!.GetFirstChild<SheetData>()!.Elements<Row>().ToArray();
                uint[] indexes = rows.Select(row => row.RowIndex!.Value).ToArray();
                Assert.Equal(indexes.Distinct().OrderBy(index => index), indexes);
                Assert.Equal(expected, rows.Where(row => row.Height != null).ToDictionary(row => row.RowIndex!.Value, row => row.Height!.Value));
            }

            stream.Position = 0;
            using var reopened = ExcelDocument.Load(stream);
            Assert.Equal("Row 2", reopened.Sheets[0].Cell(2, 1).GetValue<string>());
            Assert.Equal("Row 5", reopened.Sheets[0].Cell(7, 1).GetValue<string>());
            Assert.Equal("Row 9", reopened.Sheets[0].Cell(11, 1).GetValue<string>());
        }

        [Fact]
        public void Batch_styling_matches_per_call_styling_and_saves_the_stylesheet_once() {
            string[] fills = { "#F8D7DA", "#E6F4EA", "#FFF3CD" };
            void WriteRow(ExcelSheet sheet, int row) {
                for (int column = 1; column <= 3; column++) {
                    sheet.Cell(row, column).SetValue(row % 7 == 0 && column == 3 ? "Two" + Environment.NewLine + "lines" : "Value " + row);
                }
                sheet.Cell(row, 1).SetFillColor(global::OfficeIMO.OfficeColor.Parse(fills[row % fills.Length])).SetBold(true);
                sheet.Cell(row, 2).SetItalic(true).SetUnderline(true).SetColor(global::OfficeIMO.OfficeColor.Parse("#1F4E79"));
                sheet.Cell(row, 3).SetBold(row % 2 == 0);
            }
            (string Worksheet, string Styles, int StyleSaves) Write(bool batch) {
                using var stream = new MemoryStream();
                int styleSaves;
                using (var document = ExcelDocument.Create(stream)) {
                    ExcelSheet sheet = document.AddSheet("Styled");
                    for (int column = 1; column <= 3; column++) {
                        sheet.Cell(1, column).SetValue("Header " + column);
                        sheet.Cell(1, column).SetBold().SetFillColor(global::OfficeIMO.OfficeColor.Parse("D9EAF7")).SetColor(global::OfficeIMO.OfficeColor.Parse("1F4E79"));
                    }
                    Func<int> saves = TrackPartSaves(document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.WorkbookStyles));
                    if (batch) {
                        sheet.Batch(target => {
                            for (int row = 2; row <= 60; row++) WriteRow(target, row);
                        });
                    } else {
                        for (int row = 2; row <= 60; row++) WriteRow(sheet, row);
                    }
                    for (int column = 1; column <= 3; column++) sheet.Range(1, column, 60, column).SetWrapText();
                    styleSaves = saves();
                    document.Save(stream);
                }

                stream.Position = 0;
                using SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false);
                return (package.WorkbookPart!.WorksheetParts.Single().Worksheet!.OuterXml,
                    package.WorkbookPart.WorkbookStylesPart!.Stylesheet!.OuterXml,
                    styleSaves);
            }

            var perCall = Write(batch: false);
            var batched = Write(batch: true);

            Assert.Equal(perCall.Worksheet, batched.Worksheet);
            Assert.Equal(perCall.Styles, batched.Styles);
            Assert.Contains("wrapText=\"1\"", batched.Styles, StringComparison.Ordinal);
            // Style edits stay in the workbook's stylesheet until the document saves: neither the batch, the WrapCells
            // ranges nor per-call styling write the styles part.
            Assert.Equal(0, batched.StyleSaves);
            Assert.Equal(0, perCall.StyleSaves);
        }

        [Fact]
        public void Batch_leaves_an_unstyled_stylesheet_alone_and_range_styling_joins_another_sheets_batch() {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create(stream)) {
                ExcelSheet data = document.AddSheet("Data");
                ExcelSheet summary = document.AddSheet("Summary");
                summary.Cell(1, 1).SetValue("Total");
                summary.Cell(1, 2).SetValue(5);
                // The workbook gets its styles part with the first styled cell.
                summary.Cell(1, 1).SetColor(global::OfficeIMO.OfficeColor.Parse("#1F4E79"));
                Func<int> saves = TrackPartSaves(document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.WorkbookStyles));

                data.Batch(sheet => {
                    for (int row = 1; row <= 20; row++) sheet.Cell(row, 1).SetValue(row);
                });
                Assert.Equal(0, saves());

                data.Batch(_ => summary.Range("A1:B1").SetBold());
                // The range styling is applied, and the styles part is written by the document save.
                Assert.True(summary.Cell(1, 2).GetStyle().Bold);
                Assert.Equal(0, saves());
                document.Save(stream);
            }

            stream.Position = 0;
            using var reopened = ExcelDocument.Load(stream);
            Assert.Equal(20D, reopened.Sheets[0].Cell(20, 1).GetValue<double>());
            Assert.True(reopened.Sheets[1].Cell(1, 1).GetStyle().Bold);
            Assert.True(reopened.Sheets[1].Cell(1, 2).GetStyle().Bold);
        }

        /// <summary>
        /// Watches an engine part for writes: the package replacing the part's content with new bytes or a new tree.
        /// Edits the engine keeps in the part's parsed tree, its worksheet grid or its pending stylesheet are not writes;
        /// the package serializes them once, when the document saves. The count is 1 once the part was written after
        /// tracking began and 0 while it was not.
        /// </summary>
        private static Func<int> TrackPartSaves(ExcelPartRef part) {
            Assert.True(part.Exists);
            ExcelPackagePart handle = part.PackagePart!;
            object initial = StoredPartContent(handle);
            return () => {
                object current = StoredPartContent(handle);
                bool unchanged = initial is byte[] bytes
                    ? current is byte[] now && now.AsSpan().SequenceEqual(bytes)
                    : ReferenceEquals(current, initial);
                return unchanged ? 0 : 1;
            };
        }

        /// <summary>The part's content as the package holds it, without serializing its tree: the tree itself, or the stored bytes.</summary>
        private static object StoredPartContent(ExcelPackagePart part) {
            if (part.Package.ParsedTree(part) is { } tree) return tree;
            using OfficePooledBytes content = part.Package.Opc.ReadPart(part.Name);
            return content.Array.AsSpan(0, content.Length).ToArray();
        }
    }
}
