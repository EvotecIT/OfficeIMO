using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(ExcelExecutionMode.Sequential, 4)]
        [InlineData(ExcelExecutionMode.Sequential, 40)]
        [InlineData(ExcelExecutionMode.Parallel, 40)]
        public void Dates_and_times_written_together_match_dates_and_times_written_one_by_one(ExcelExecutionMode mode, int rows) {
            object[] samples = {
                new DateTime(1900, 2, 28, 18, 0, 0), new DateTimeOffset(2024, 2, 29, 6, 30, 0, TimeSpan.Zero), new TimeSpan(30, 15, 0),
#if NET6_0_OR_GREATER
                new DateOnly(1903, 12, 31), new TimeOnly(13, 45), new DateOnly(2024, 2, 29),
#endif
            };
            foreach (ExcelDateSystem dateSystem in new[] { ExcelDateSystem.NineteenHundred, ExcelDateSystem.NineteenFour }) {
                using var document = ExcelDocument.Create();
                document.DateSystem = dateSystem;
                ExcelSheet single = document.AddSheet("Single"), together = document.AddSheet("Together");
                var cells = Enumerable.Range(0, rows).SelectMany(row => samples.Select((value, column) => (row + 1, column + 1, value))).ToArray();
                foreach ((int row, int column, object value) in cells) single.Cell(row, column).Value(value);
                together.SetValues(cells, mode);

                var expectedRows = single.GetWorksheetGridIncludingPendingCells().Rows;
                var actualRows = together.GetWorksheetGridIncludingPendingCells().Rows;
                foreach ((int row, int column, object value) in cells) {
                    ExcelGridCell expected = expectedRows[row - 1].Cells()[column - 1], actual = actualRows[row - 1].Cells()[column - 1];
                    Assert.True((expected.ValueText, expected.ValueType, expected.StyleIndex) == (actual.ValueText, actual.ValueType, actual.StyleIndex),
                        $"{value.GetType().Name} in row {row}, {dateSystem}: {expected.ValueText}, style {expected.StyleIndex}, became {actual.ValueText}, style {actual.StyleIndex}");
                }
            }
        }

        [Fact]
        public void WorksheetValidationHonorsDiagnosticsConfiguration() {
            string filePath = Path.Combine(_directoryWithFiles, "WorksheetValidation.Diagnostics.xlsx");

            using var document = ExcelDocument.Create(filePath);
            var sheet = document.AddSheet("Data");

            var cells = Enumerable.Range(1, 10).Select(i => (i, 1, (object)$"Value {i}"));
            sheet.SetValues(cells, ExcelExecutionMode.Parallel);

            var firstCell = sheet.GetWorksheetGridIncludingPendingCells().Rows[0].Cells()[0];
            firstCell.Reference = "A99";

            var disabled = new ExcelExecutionPolicy { WorksheetValidation = ExcelWorksheetValidationMode.Disabled };
            WorksheetIntegrityValidator.Validate(sheet, disabled);

            var diagnosticsOnly = new ExcelExecutionPolicy { WorksheetValidation = ExcelWorksheetValidationMode.DiagnosticsOnly };
            WorksheetIntegrityValidator.Validate(sheet, diagnosticsOnly);

            diagnosticsOnly.DiagnosticsRequested = true;
            var ex = Assert.Throws<InvalidOperationException>(() => WorksheetIntegrityValidator.Validate(sheet, diagnosticsOnly));
            Assert.Contains("does not match", ex.Message, StringComparison.OrdinalIgnoreCase);
        }

#if DEBUG
        [Fact]
        public void DebugWorksheetValidationDetectsOutOfOrderMarkup() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            var worksheet = sheet.WorksheetMetadataRoot;
            const int spreadsheet = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML;
            worksheet.InsertBefore(worksheet.CreateElement(spreadsheet, "pageMargins"), worksheet.FirstChild);
            var policy = new ExcelExecutionPolicy { WorksheetValidation = ExcelWorksheetValidationMode.Always };
            var error = Assert.Throws<InvalidOperationException>(() => WorksheetIntegrityValidator.Validate(sheet, policy));
            Assert.Contains("out-of-order", error.Message, StringComparison.OrdinalIgnoreCase);
        }
#endif

        [Fact]
        public void WorksheetValidationDetectsStructuralCorruption() {
            string filePath = Path.Combine(_directoryWithFiles, "WorksheetValidation.Corruption.xlsx");

            using var document = ExcelDocument.Create(filePath);
            var sheet = document.AddSheet("Data");

            var cells = Enumerable.Range(1, 5).SelectMany(row =>
                Enumerable.Range(1, 3).Select(col => (row, col, (object)$"R{row}C{col}")));
            sheet.SetValues(cells, ExcelExecutionMode.Parallel);

            var secondRow = sheet.GetWorksheetGridIncludingPendingCells().Rows[1];
            secondRow.RowIndex = 1;

            var policy = new ExcelExecutionPolicy { WorksheetValidation = ExcelWorksheetValidationMode.Always };
            var ex = Assert.Throws<InvalidOperationException>(() => WorksheetIntegrityValidator.Validate(sheet, policy));
            Assert.Contains("non-increasing row indices", ex.Message, StringComparison.OrdinalIgnoreCase);
        }


    }
}
