using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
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

            policy.UseOpenXmlValidatorInDebug = false;
            WorksheetIntegrityValidator.Validate(sheet, policy);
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
