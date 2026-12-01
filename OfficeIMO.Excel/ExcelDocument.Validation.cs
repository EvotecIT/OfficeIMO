using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Core.Internal;
using System.IO.Packaging;
using System.Xml;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        /// <summary>
        /// Validates the document using the specified file format version.
        /// </summary>
        /// <param name="fileFormatVersion">File format version to validate against.</param>
        /// <returns>List of validation errors.</returns>
        public List<OfficeOpenXmlValidationError> ValidateDocument(
            OfficeOpenXmlFileFormatVersion fileFormatVersion = OfficeOpenXmlFileFormatVersion.Microsoft365) {
            OpenXmlValidator validator = new OpenXmlValidator(fileFormatVersion.ToOpenXml());
            return ValidateCurrentPackage(validator, error => error.ToOfficeValidationError());
        }

        private List<T> ValidateCurrentPackage<T>(OpenXmlValidator validator, Func<ValidationErrorInfo, T> convert) {
            MaterializeDeferredDataSetImport();
            CommitPendingPartStreams();
            var worksheets = CollectLoadedWorksheetGrids();
            if (worksheets.Count == 0) return validator.Validate(_spreadSheetDocument).Select(convert).ToList();

            using FileStream snapshot = OfficeTemporaryFile.Create("OfficeIMO.Excel-Validation-", ".tmp", FileOptions.SequentialScan, out _);
            using (_spreadSheetDocument.Clone(snapshot)) { }
            using FileStream assembled = OfficeTemporaryFile.Create("OfficeIMO.Excel-Validation-Grid-", ".tmp", FileOptions.SequentialScan, out _);
            RewritePackageWithOwnedParts(snapshot, assembled, CollectLoadedCarriageReturnParts(WorkbookPartRoot), worksheets);
            assembled.Position = 0;
            using SpreadsheetDocument package = SpreadsheetDocument.Open(assembled, false);
            return validator.Validate(package).Select(convert).ToList();
        }

#if DEBUG
        internal static void ValidateWorksheetSchema(ExcelSheet sheet) {
            using var xml = new MemoryStream();
            ExcelSheet.WriteWorksheet(sheet.GetOrCreateSheetData(), xml);
            var worksheet = new Worksheet(System.Text.Encoding.UTF8.GetString(xml.ToArray()));
            var validator = new OpenXmlValidator();
            ValidationErrorInfo? error = validator.Validate(worksheet).FirstOrDefault();
            if (error != null) {
                throw new InvalidOperationException($"OpenXmlValidator failure in worksheet '{sheet.Name}': {error.Description}");
            }
        }
#endif
    }
}
