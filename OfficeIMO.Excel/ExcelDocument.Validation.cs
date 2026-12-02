namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int MaximumDocumentValidationErrors = 1000;

        /// <summary>
        /// Checks the current workbook package, relationships, worksheet structure, cell and style references,
        /// selected print settings, conditional formatting colors and table styles, and basic chart and query-table markup.
        /// </summary>
        /// <remarks>
        /// The target version selects supported markup-compatibility branches. This check covers a subset of the
        /// Open XML schemas. It does not validate font child sequences, chart extension schemas, formula semantics,
        /// or all cross-part constraints. Findings use OfficeIMO rule IDs and paths.
        /// </remarks>
        /// <param name="fileFormatVersion">Office version to use when selecting markup-compatibility branches.</param>
        /// <returns>Structural validation findings.</returns>
        public List<OfficeOpenXmlValidationError> ValidateDocument(
            OfficeOpenXmlFileFormatVersion fileFormatVersion = OfficeOpenXmlFileFormatVersion.Microsoft365) {
            if (fileFormatVersion < OfficeOpenXmlFileFormatVersion.Office2007
                || fileFormatVersion > OfficeOpenXmlFileFormatVersion.Microsoft365)
                throw new ArgumentOutOfRangeException(nameof(fileFormatVersion));

            return ValidateCurrentStructure(MaximumDocumentValidationErrors, fileFormatVersion).Select(issue =>
                new OfficeOpenXmlValidationError(issue.Code, GetValidationType(issue), issue.Message, issue.Path,
                    issue.PartName, nodeName: null, relatedPartUri: null, relatedNodeName: null)).ToList();
        }

        /// <summary>
        /// Validates the current workbook structure and returns error messages (if any).
        /// Useful for troubleshooting "Repaired Records" issues in Excel.
        /// </summary>
        public IReadOnlyList<string> ValidateOpenXml() =>
            ValidateCurrentStructure(MaximumDocumentValidationErrors, OfficeOpenXmlFileFormatVersion.Office2007, normalizeWorksheetOrder: true)
                .Select(issue => $"{GetValidationType(issue)}: {issue.Message} at {issue.Path}").ToList();

        private static OfficeOpenXmlValidationErrorType GetValidationType(ExcelPackageStructureIssue issue) =>
            issue.Code switch {
                "package" or "workbook-part" or "sheet-relationship" or "sheet-relationship-type"
                    or "relationship-target" or "content-type" => OfficeOpenXmlValidationErrorType.Package,
                "cell-shared-string" => OfficeOpenXmlValidationErrorType.Semantic,
                _ => OfficeOpenXmlValidationErrorType.Schema
            };
    }
}
