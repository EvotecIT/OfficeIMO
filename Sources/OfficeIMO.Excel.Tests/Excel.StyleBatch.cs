using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Style_changes_reach_the_styles_part_before_the_package_is_handed_out() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Styled");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(1, 1).FillColor(OfficeColor.Parse("#C00000"));

            WorkbookStylesPart stylesPart = document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!;
            using (var reader = new StreamReader(stylesPart.GetStream(FileMode.Open, FileAccess.Read))) {
                Assert.Contains("FFC00000", reader.ReadToEnd());
            }

            sheet.Cell(2, 1).FillColor(OfficeColor.Parse("#00B050"));
            stylesPart = document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!;
            using (var reader = new StreamReader(stylesPart.GetStream(FileMode.Open, FileAccess.Read))) {
                Assert.Contains("FF00B050", reader.ReadToEnd());
            }
        }

        [Fact]
        public void Ranges_styled_from_several_threads_keep_every_change() {
            const int rows = 400;
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= rows; row++) {
                sheet.Cell(row, 1).Value("Item " + row);
                sheet.Cell(row, 2).Value(row * 1.5);
                sheet.Cell(row, 3).Value(new DateTime(2025, 1, 1).AddDays(row));
            }

            OfficeColor[] fills = { OfficeColor.Parse("#C00000"), OfficeColor.Parse("#00B050"), OfficeColor.Parse("#0070C0") };
            Parallel.For(0, rows * 2, new ParallelOptions { MaxDegreeOfParallelism = 8 }, index => {
                int row = index / 2 + 1;
                if (index % 2 == 0) sheet.Range(row, 1, row, 3).Bold = true;
                else sheet.Range(row, 1, row, 3).FillColor(fills[row % 3]);
            });

            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using ExcelDocument reopened = ExcelDocument.Load(output);
            for (int row = 1; row <= rows; row++) {
                for (int column = 1; column <= 3; column++) {
                    ExcelCell cell = reopened.Sheets[0].Cell(row, column);
                    Assert.True(cell.GetStyle().Bold);
                    Assert.Equal(fills[row % 3], cell.GetStyle().FillColor);
                    Assert.Equal(column == 3, cell.GetStyle().IsDateLike);
                }
            }
        }

        [Fact]
        public void Wrap_text_batch_can_run_in_another_sheets_workbook_batch() {
            string path = Path.Combine(_directoryWithFiles, "WrapTextBatch.CrossSheet.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var first = document.AddSheet("First");
                var second = document.AddSheet("Second");
                first.Cell(1, 1).Value("First value");
                second.Cell(1, 1).Value("Second value");
                first.Batch(_ => second.Cell(1, 1).WrapText());
                document.Save();
            }
            using var reopened = ExcelDocument.Load(path);
            Assert.Equal("First value", reopened.Sheets[0].Cell(1, 1).GetValue<string>());
            Assert.False(reopened.Sheets[0].Cell(1, 1).GetStyle().WrapText);
            Assert.Equal("Second value", reopened.Sheets[1].Cell(1, 1).GetValue<string>());
            Assert.True(reopened.Sheets[1].Cell(1, 1).GetStyle().WrapText);
        }

        [Fact]
        public void Wrap_text_batch_saves_styles_once_and_preserves_sparse_cell_formatting() {
            string path = Path.Combine(_directoryWithFiles, "WrapTextBatch.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Styled");
                var selected = Enumerable.Range(1, 64).Select(row => (Row: row, Column: row % 2 == 0 ? 3 : 1)).ToArray();
                foreach (var cell in selected) {
                    sheet.Cell(cell.Row, cell.Column).Value(cell.Row);
                    sheet.Cell(cell.Row, cell.Column).Bold();
                    sheet.Cell(cell.Row, cell.Column).NumberFormat("0.00");
                }
                Func<int> saves = TrackPartSaves(document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.WorkbookStyles));
                sheet.Batch(batch => { foreach (var cell in selected) batch.Cell(cell.Row, cell.Column).WrapText(); });
                // The batch keeps its style edits in the workbook's stylesheet; the document save writes the styles part.
                Assert.Equal(0, saves());
                document.Save();
            }
            using var reopened = ExcelDocument.Load(path);
            ExcelSheet saved = reopened.Sheets[0];
            Assert.Equal(64, saved.EnumerateCells().Count());
            foreach (var cell in saved.EnumerateCells()) {
                var style = saved.Cell(cell.Row, cell.Column).GetStyle();
                Assert.True(style.WrapText && style.Bold);
                Assert.Equal("0.00", style.NumberFormatCode);
            }
        }

        [Fact]
        public void Range_style_merges_into_each_existing_cell_style_and_shares_the_result_between_equal_styles() {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Styled");
                for (int row = 1; row <= 3; row++) {
                    for (int column = 1; column <= 4; column++) sheet.Cell(row, column).Value(row * 10 + column);
                }
                // Column A is red, column B green, column C formatted as a number, column D unstyled.
                sheet.Range("A1:A3").FillColor(OfficeColor.Parse("#C00000"));
                sheet.Range("B1:B3").FillColor(OfficeColor.Parse("#00B050"));
                sheet.Range("C1:C3").NumberFormat("0.00");
                // A two-area range: rows 1 and 3 become bold and keep their fills and formats; row 2 stays as it was.
                sheet.Range("A1:D1 A3:D3").Bold();
                document.Save(stream);
            }

            stream.Position = 0;
            using var reopened = ExcelDocument.Load(stream);
            ExcelSheet saved = reopened.Sheets[0];
            foreach (int row in new[] { 1, 3 }) {
                Assert.True(saved.Cell(row, 1).GetStyle().Bold);
                Assert.Equal("FFC00000", saved.Cell(row, 1).GetStyle().FillColorArgb);
                Assert.True(saved.Cell(row, 2).GetStyle().Bold);
                Assert.Equal("FF00B050", saved.Cell(row, 2).GetStyle().FillColorArgb);
                Assert.True(saved.Cell(row, 3).GetStyle().Bold);
                Assert.Equal("0.00", saved.Cell(row, 3).GetStyle().NumberFormatCode);
                Assert.True(saved.Cell(row, 4).GetStyle().Bold);
                Assert.Null(saved.Cell(row, 4).GetStyle().FillColorArgb);
            }
            for (int column = 1; column <= 4; column++) {
                Assert.False(saved.Cell(2, column).GetStyle().Bold);
                // Cells that had one style before take one merged style, so rows 1 and 3 match column by column.
                Assert.Equal(saved.Cell(1, column).GetStyle().StyleIndex, saved.Cell(3, column).GetStyle().StyleIndex);
            }
            Assert.Equal(4, Enumerable.Range(1, 4).Select(column => saved.Cell(1, column).GetStyle().StyleIndex).Distinct().Count());
        }

        [Fact]
        public void Converter_style_tables_reuse_distinct_styles_and_save_a_valid_workbook() {
            string path = Path.Combine(_directoryWithFiles, "ConversionStyleBatch.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Styled");
                ExcelSheet second = document.AddSheet("Second");
                sheet.PrepareCellStyleTables();
                for (int row = 1; row <= 256; row++) {
                    string color = row.ToString("X6");
                    string format = "0.00\"" + row + "\"";
                    for (int column = 1; column <= 2; column++) {
                        sheet.Cell(row, column).Value(row);
                        sheet.Cell(row, column).FillColor(OfficeColor.Parse(color));
                        sheet.Cell(row, column).Border(ExcelBorderStyle.Thin, OfficeColor.Parse(color));
                        sheet.Cell(row, column).FontFamily("Bounded Font");
                        sheet.Cell(row, column).NumberFormat(format);
                    }
                }
                second.Cell(1, 1).Value(7);
                second.Cell(1, 1).FillColor(OfficeColor.Parse("ABCDEF"));
                second.Cell(1, 1).NumberFormat("0.00\"other\"");
                document.Save();
            }

            using (var package = SpreadsheetDocument.Open(path, false)) {
                Stylesheet styles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                Assert.Equal(259, styles.Fills!.ChildElements.Count);
                Assert.Equal(257, styles.Borders!.ChildElements.Count);
                Assert.Equal(257, styles.NumberingFormats!.ChildElements.Count);
                Assert.True(styles.CellFormats!.ChildElements.Count < 1_300);
            }
            using (var reopened = ExcelDocument.Load(path)) {
                ExcelSheet sheet = reopened.Sheets[0];
                Assert.Equal("Bounded Font", sheet.Cell(256, 2).GetStyle().FontFamily);
                Assert.Equal("0.00\"256\"", sheet.Cell(256, 2).GetStyle().NumberFormatCode);
                Assert.Equal("FF000100", sheet.Cell(256, 2).GetStyle().FillColorArgb);
                Assert.Equal("thin", sheet.Cell(256, 2).GetStyle().Border!.Top!.Style);
                Assert.Equal("FF000100", sheet.Cell(256, 2).GetStyle().Border!.Top!.ColorArgb);
                Assert.Equal("0.00\"other\"", reopened.Sheets[1].Cell(1, 1).GetStyle().NumberFormatCode);
            }
        }
    }
}
