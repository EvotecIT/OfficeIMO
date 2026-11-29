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
            var listErrors = new List<OfficeOpenXmlValidationError>();
            SpreadsheetDocument package = _spreadSheetDocument;
            CommitPendingStylesheet();
            OpenXmlValidator validator = new OpenXmlValidator(fileFormatVersion.ToOpenXml());
            foreach (ValidationErrorInfo error in validator.Validate(package)) {
                listErrors.Add(error.ToOfficeValidationError());
            }
            return listErrors;
        }

#if DEBUG
        internal static void ValidateWorksheetSchema(object worksheet, string sheetName) {
            var validator = new OpenXmlValidator();
            ValidationErrorInfo? error = validator.Validate((OpenXmlElement)worksheet).FirstOrDefault();
            if (error != null) {
                throw new InvalidOperationException($"OpenXmlValidator failure in worksheet '{sheetName}': {error.Description}");
            }
        }
#endif
    }
}
