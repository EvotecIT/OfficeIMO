using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private MutationPlanScanBudget CreateMutationPlanScanBudget(ExcelMutationPlanOptions options) {
            EnsureMutationPlanPartsFitWithinBudget(options);
            return new MutationPlanScanBudget(
                options.MaxScannedElements,
                options.MaxScannedCharacters);
        }

        private static IEnumerable<T> InspectMutationPlanElements<T>(
            IEnumerable<T> elements,
            MutationPlanScanBudget? budget) {
            foreach (T element in elements) {
                budget?.Consume();
                yield return element;
            }
        }

        private void ValidateA1MutationReferenceMode(string operation) {
            OfficeXmlNode workbook = ExcelPartRef.Workbook(_excelDocument).Root;
            OfficeXmlNode calculations = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "calcPr");
            if (calculations.Attribute("refMode") == "R1C1") {
                throw new InvalidOperationException(
                    $"{operation} are not supported while the workbook uses R1C1 reference mode. Switch to A1 reference mode first.");
            }
        }

        /// <summary>Rejects a stale plan whose captured worksheet relationship is no longer active in the workbook.</summary>
        internal void EnsureWorksheetCapturedByMutationPlanIsActive() {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            if (workbook.GetIdOfPart(worksheet) is string relationshipId) {
                OfficeXmlNode sheets = workbook.Root.Child(spreadsheet, "sheets");
                foreach (OfficeXmlNode sheet in sheets.Children(spreadsheet, "sheet")) {
                    if (string.Equals(sheet.Attribute(OfficeXmlNamespaces.Relationships, "id"), relationshipId, StringComparison.Ordinal)) return;
                }
            }

            throw new InvalidOperationException(
                "The worksheet captured by this Excel mutation plan is no longer part of the workbook.");
        }

        private void ValidatePackageMutationReferenceSafety(
            string operation,
            Action? consumeScannedElement = null,
            ExcelReference? rewriteBoundary = null,
            ExcelCellShiftDirection? cellShiftDirection = null,
            Func<ExcelReference, ExcelReference?>? capacityTransform = null,
            ExcelFormulaAxisShift? plainFormulaShift = null,
            Func<OfficeXmlNode, string, IReadOnlyList<(int Row, int Column)>>? firstRuleCell = null) {
            ValidateA1MutationReferenceMode(operation);
            _excelDocument.ValidateMutationReferencesCanBeRewritten(
                this,
                operation,
                consumeScannedElement,
                rewriteBoundary,
                cellShiftDirection,
                capacityTransform,
                plainFormulaShift,
                firstRuleCell);
        }
    }
}
