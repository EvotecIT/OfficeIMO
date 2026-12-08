using OfficeIMO.Excel;

namespace OfficeIMO.Tests {
    internal static class ExcelValidationFindings {
        /// <summary>Validation findings without the notice that extended-chart schema coverage is incomplete.</summary>
        internal static IReadOnlyList<OfficeOpenXmlValidationError> StructuralFindings(this ExcelDocument document) =>
            document.ValidateDocument().Where(error => error.Id != "schema-coverage-incomplete").ToList();
    }
}
