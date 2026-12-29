using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        /// <summary>
        /// Edits made after a sheet's rows are written, each run once on the buffered cells and once on the same cells
        /// in the worksheet. The first 127 cells are also in the worksheet, so edits reach both sides of that point.
        /// </summary>
        public static IEnumerable<object[]> EditsAfterBufferedRows() {
            yield return new object[] { "second-pass columns", (Action<ExcelSheet>)(sheet => {
                for (int row = 2; row <= 201; row++) sheet.Cell(row, 5).Formula($"B{row}*2");
                for (int row = 2; row <= 201; row += 3) sheet.Cell(row, 4).Value(row % 2 == 0 ? "even" : "two\nlines");
                for (int row = 201; row >= 2; row -= 20) sheet.Cell(row, 6).Value(new DateTime(2025, 1, 1).AddDays(row));
                sheet.Cell(12, 4).Value(12.5);
                sheet.Cell(120, 5).Formula("B120*3");
            }) };
            yield return new object[] { "styled ranges between writes", (Action<ExcelSheet>)(sheet => {
                sheet.Range("A1:C1").Bold();
                sheet.Range("B2:E201").FillColor(OfficeColor.Parse("#DDEBF7"));
                for (int row = 100; row <= 140; row++) sheet.Cell(row, 5).Value(row);
                sheet.Range("C30:E150").NumberFormat("0.000");
                sheet.Cell(203, 1).Value("after");
                sheet.Range("A203:B204").Italic();
            }) };
            yield return new object[] { "inserted rows", (Action<ExcelSheet>)(sheet => {
                for (int row = 2; row <= 201; row++) sheet.Cell(row, 4).Formula($"B{row}+B$150");
                sheet.RowHeight(160, OfficeLength.Points(40));
                sheet.Range("G150:H152").Merge();
                sheet.InsertRows(20, 2);
                sheet.Cell(21, 2).Value("inserted near the top");
                sheet.InsertRows(170);
                sheet.Cell(170, 1).Value("inserted near the end");
                sheet.Cell(170, 4).Formula("B171-1");
                sheet.InsertRows(1);
                sheet.Cell(1, 3).Value("title");
                sheet.InsertRows(900);
            }) };
        }

        [Theory]
        [MemberData(nameof(EditsAfterBufferedRows))]
        public void CellValueBuffer_EditsKeepTheContentOfTheDomRoute(string edits, Action<ExcelSheet> edit) {
            List<string> Saved(bool materializeFirst) {
                using ExcelDocument document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Data");
                ExcelSheet summary = document.AddSheet("Summary");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(1, 3).Value("When");
                WriteBufferedRows(sheet, firstRow: 2, rows: 200);
                for (int row = 1; row <= 100; row++) {
                    summary.Cell(row, 1).Value(row);
                    summary.Cell(row, 2).Formula($"Data!B{row + 100}+A{row}");
                }

                if (materializeFirst) {
                    document.OpenDeferredPackage("worksheet route");
                    sheet.MaterializePendingDirectCellValues();
                    summary.MaterializePendingDirectCellValues();
                }

                edit(sheet);
                Assert.Equal(!materializeFirst, document.HasPendingDirectCellValues);
                // A read between the edits and the save changes nothing.
                Assert.Equal(1, summary.Cell(1, 1).GetValue<int>());
                using var output = new MemoryStream();
                document.Save(output);
                output.Position = 0;
                using ExcelDocument reopened = ExcelDocument.Load(output);
                Assert.Empty(reopened.ValidateDocument());
                return reopened.Sheets.SelectMany(DescribeRows).ToList();
            }

            List<string> expected = Saved(materializeFirst: true);
            Assert.True(expected.Count > 800, edits);
            Assert.Equal(expected, Saved(materializeFirst: false));
        }

        private static IEnumerable<string> DescribeRows(ExcelSheet sheet) {
            foreach (ExcelGridRow row in sheet.GetOrCreateSheetData().Rows.ToList()) {
                yield return $"{sheet.Name} row {row.RowIndex} height {row.Height}";
                foreach (ExcelGridCell cell in row.Cells().ToList()) {
                    (int number, int column) = ExcelA1.ParseCellRef(cell.Reference!);
                    ExcelCellData value = sheet.Cell(number, column).GetValue();
                    ExcelCellStyleInfo style = sheet.GetCellStyle(number, column);
                    yield return $"{sheet.Name}!{cell.Reference} {value.Kind} {value.Value} ={cell.CellFormula?.Text} calculate {cell.CellFormula?.CalculateCell}"
                        + $" format {style.NumberFormatCode} bold {style.Bold} italic {style.Italic} color {style.FontColorArgb} underline {style.Underline}"
                        + $" fill {style.FillColorArgb} wrap {style.WrapText}";
                }
            }

            foreach (string merged in sheet.GetMergedRanges().Select(range => range.ToString()!)) yield return merged;
        }

        [Theory]
        [InlineData(5)]
        [InlineData(80)]
        public void FormattedCellsKeepTheirContentWhenTheWorkbookOpensAfterThem(int rows) {
            byte[] Save(bool openAfterCells) {
                using ExcelDocument document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Data");
                for (int column = 1; column <= 4; column++) sheet.Cell(1, column).Value("H" + column);
                for (int column = 1; column <= 4; column++) sheet.Cell(1, column).Bold = true;
                for (int row = 2; row <= rows + 1; row++) {
                    sheet.Cell(row, 1).Value(row);
                    sheet.Cell(row, 2).Value(new DateTime(2026, 1, 1).AddDays(row));
                    if (row % 2 == 0) sheet.Cell(row, 2).NumberFormat = "yyyy-mm";
                    sheet.Cell(row, 3).Value(row / 4M);
                    sheet.Cell(row, 3).NumberFormat = "0.00";
                    sheet.Cell(row, 3).Italic = true;
                }
                sheet.Cell(3, 3).Value("replaced");
                sheet.Cell(3, 1).Value(new DateTime(2026, 2, 3));
                sheet.Cell(4, 4).Bold = true;
                sheet.Cell(rows + 2, 1).Value("last");
                sheet.Cell(rows + 2, 1).Italic = true;
                // Reading the column widths needs the package, so the recorded cells move into the opened worksheet.
                if (openAfterCells) sheet.AutoFitColumn(3);
                using var output = new MemoryStream();
                document.Save(output);
                return output.ToArray();
            }

            string[] Cells(byte[] workbook) {
                using ExcelDocument document = ExcelDocument.Load(new MemoryStream(workbook));
                ExcelSheet sheet = document.Sheets[0];
                return Enumerable.Range(1, rows + 2).SelectMany(row => Enumerable.Range(1, 4).Select(column => {
                    ExcelCell cell = sheet.Cell(row, column);
                    return $"{row},{column}: {cell.GetValue<object>()} | {cell.NumberFormat} | {cell.Bold} | {cell.Italic}";
                })).ToArray();
            }

            string[] recorded = Cells(Save(openAfterCells: false));
            Assert.Contains("3,3: replaced | 0.00 | False | True", recorded);
            Assert.Equal(recorded, Cells(Save(openAfterCells: true)));
        }

        [Fact]
        public void FormattingARowFormatsItsCellsAndNoOthers() {
            const int rows = 300, shortRow = 292;
            var date = new DateTime(2026, 1, 1);
            OfficeColor Fill(int row) => OfficeColor.FromRgb((byte)(row / 10 % 12 * 20), 100, 200);
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= rows; row++) {
                // Even rows end at B and odd rows start at C, so the columns run on from one row into the next.
                sheet.Cell(row, row % 2 == 0 ? 1 : 3).Value("row " + row);
                sheet.Cell(row, row % 2 == 0 ? 2 : 4).Value(date);
                if (row % 10 == 0) sheet.Range(row, 1, row, 4).FillColor(Fill(row));
            }
            sheet.Range(shortRow, 1, shortRow, 4).Bold = true;

            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
            for (int row = 1; row <= rows; row++) {
                for (int column = 1; column <= 4; column++) {
                    ExcelCell cell = saved.Sheets[0].Cell(row, column);
                    bool written = row % 2 == 0 ? column <= 2 : column >= 3;
                    Assert.Equal(row == shortRow, cell.Bold);
                    Assert.Equal(row % 10 == 0 ? Fill(row) : null, cell.FillColor);
                    if (written && column % 2 == 0) Assert.Equal(sheet.Cell(2, 2).NumberFormat, cell.NumberFormat);
                    if (written && column % 2 != 0) Assert.Equal("row " + row, cell.GetValue<string>());
                }
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task ASaveWritesOnlyItsOwnCellsWhenTheWorkbookIsDisposedMeanwhile(bool styled) {
            const int rows = 60_000;
            ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= rows; row++) {
                sheet.Cell(row, 1).Value(row);
                sheet.Cell(row, 2).Value("row " + row);
            }
            if (styled) sheet.Range("A1:B1").Bold = true;

            using var output = new PausedStream();
            Task save = Task.Run(() => document.Save(output));
            await output.Started;
            // A second save that ends first does not end the protection of the one still running.
            using (var second = new PausedStream()) {
                Task overlapping = Task.Run(() => document.Save(second));
                second.Resume();
                await overlapping;
            }
            document.Dispose();
            Assert.Throws<ObjectDisposedException>(() => document.Save(new MemoryStream()));
            // Another workbook takes whatever the first one gave back.
            using (ExcelDocument other = ExcelDocument.Create()) {
                ExcelSheet cells = other.AddSheet("Other");
                for (int row = 1; row <= rows; row++) {
                    cells.Cell(row, 1).Value(-1);
                    cells.Cell(row, 2).Value("other");
                }
                output.Resume();
                await Assert.ThrowsAsync<ObjectDisposedException>(() => save);
            }

            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(output.ToArray()));
            for (int row = 1; row <= rows; row += 997) {
                Assert.Equal(row, saved.Sheets[0].Cell(row, 1).GetValue<int>());
                Assert.Equal("row " + row, saved.Sheets[0].Cell(row, 2).GetValue<string>());
            }
        }

        /// <summary>Holds the first large write until it is told to go on.</summary>
        private sealed class PausedStream : MemoryStream {
            private readonly TaskCompletionSource<bool> _started = new(TaskCreationOptions.RunContinuationsAsynchronously);
            private readonly ManualResetEventSlim _resumed = new(false);

            internal Task Started => _started.Task;

            internal void Resume() => _resumed.Set();

            public override void Write(byte[] buffer, int offset, int count) {
                if (count > 4096 && _started.TrySetResult(true)) _resumed.Wait();
                base.Write(buffer, offset, count);
            }

#if NET
            public override void Write(ReadOnlySpan<byte> buffer) {
                if (buffer.Length > 4096 && _started.TrySetResult(true)) _resumed.Wait();
                base.Write(buffer);
            }
#endif
        }

        [Fact]
        public void CellValueBuffer_ReadsGiveTheValuesTheWorksheetGives() {
            static List<string> Read(bool materializeFirst) {
                using ExcelDocument document = CreateBufferedWorkbook();
                ExcelSheet sheet = document.AddSheet("Data");
                WriteMixedBufferedCells(sheet);
                sheet.Cell(40, 8).Value("late");
                sheet.Cell(41, 8).Value(-0.0);
                sheet.Cell(83, 1).Value("_x0041_ \u0001");
                sheet.Cell(83, 2).Value(string.Empty);
                sheet.Cell(83, 3).Value(double.NaN);
                if (materializeFirst) sheet.MaterializePendingDirectCellValues();

                var values = new List<string>();
                // The last row holds a value that is read from the worksheet, which ends the buffering.
                for (int row = 1; row <= 84; row++) {
                    for (int column = 1; column <= 8; column++) {
                        ExcelCell cell = sheet.Cell(row, column);
                        ExcelCellData value = cell.GetValue();
                        values.Add($"{row}:{column} {value.Kind} {value.Value} {value.CachedText} {value.Formula}"
                            + $" text {cell.GetValue<string>()} number {(cell.TryGetValue(out double number) ? number : -1)}"
                            + $" date {(cell.TryGetValue(out DateTime date) ? date : default):O} whole {(cell.TryGetValue(out int? whole) ? whole : -1)}");
                    }

                    if (row == 80) Assert.Equal(!materializeFirst, document.HasPendingDirectCellValues);
                }

                return values;
            }

            Assert.Equal(Read(materializeFirst: true), Read(materializeFirst: false));
        }

        // The shared-string table is read only when a change needs it, and its reference count still follows the cells.
        [Theory]
        [InlineData(2, 4)]
        [InlineData(1, 3)]
        public void NumberWrittenIntoALoadedWorkbookKeepsItsSharedStrings(int column, int references) {
            using var source = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Data");
                for (int row = 1; row <= 4; row++) {
                    sheet.Cell(row, 1).Value(row % 2 == 0 ? "even" : "odd");
                    sheet.Cell(row, 2).Value(row);
                }

                sheet.Cell(5, 2).Formula("SUM(B1:B4)");
                document.Save(source, new ExcelSaveOptions { FastPackageWriter = false });
            }

            source.Position = 0;
            using var output = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Load(source)) {
                document.Sheets[0].Cell(4, column).Value(40);
                document.Calculate();
                document.Save(output);
            }

            output.Position = 0;
            using ExcelDocument reopened = ExcelDocument.Load(output);
            var table = reopened.SdkSnapshot().WorkbookPart!.SharedStringTablePart!.SharedStringTable!;
            Assert.Equal(new[] { "odd", "even" }, table.Elements<DocumentFormat.OpenXml.Spreadsheet.SharedStringItem>().Select(item => item.InnerText));
            Assert.Equal((uint)references, table.Count!.Value);
            Assert.Equal(40, reopened.Sheets[0].Cell(4, column).GetValue<int>());
            Assert.Equal("odd", reopened.Sheets[0].Cell(3, 1).GetValue<string>());
        }
    }
}
