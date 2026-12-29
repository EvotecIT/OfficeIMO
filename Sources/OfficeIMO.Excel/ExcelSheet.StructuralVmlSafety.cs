using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private void ValidateStructuralVmlControlSafety(MutationPlanScanBudget? budget = null) {
            CommitWorkbookNoteDrawings();
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            IEnumerable<ExcelPartRef> worksheets = workbook.PartsOfKind(ExcelPartKind.Worksheet);
            IEnumerable<ExcelPartRef> workbookVmlParts = worksheets
                .Concat(workbook.PartsOfKind(ExcelPartKind.DialogSheet))
                .Concat(workbook.PartsOfKind(ExcelPartKind.Chartsheet))
                .SelectMany(part => part.PartsOfKind(ExcelPartKind.VmlDrawing)).Distinct();
            bool hasUnsupportedControl = false;
            foreach (ExcelPartRef worksheetPart in InspectMutationPlanElements(worksheets, budget)) {
                if (InspectMutationPlanElements(StructuralWorksheetMarkup(worksheetPart.Root, "controls"), budget).Any()
                    || InspectMutationPlanElements(worksheetPart.PartsOfKind(ExcelPartKind.ControlProperties), budget).Any()) {
                    hasUnsupportedControl = true;
                    break;
                }
            }
            if (hasUnsupportedControl || ContainsUnsupportedVmlFormControl(workbookVmlParts, budget)) {
                throw new InvalidOperationException(
                    "Cannot structurally edit a workbook containing form controls because their anchors and cross-sheet links cannot yet be remapped safely.");
            }
            if (HasNotesIn()) RequireReadableCommentDrawing();
            ExcelPartRef current = ExcelPartRef.WorksheetForMetadata(this);
            if (InspectMutationPlanElements(StructuralWorksheetMarkup(WorksheetMetadataRoot, "oleObjects"), budget).Any()
                || InspectMutationPlanElements(current.PartsOfKind(ExcelPartKind.EmbeddedObject), budget).Any()) {
                throw new InvalidOperationException(
                    "Cannot structurally edit a worksheet containing embedded OLE objects because their VML anchors cannot yet be remapped safely.");
            }
            if (current.FirstPartOfKind(ExcelPartKind.SingleCellTable).Exists) {
                budget?.Consume();
                throw new InvalidOperationException(
                    "Cannot edit rows on a worksheet containing single-cell XML mappings because their mapped references cannot yet be remapped safely.");
            }
            if (InspectMutationPlanElements(workbook.PartsOfKind(ExcelPartKind.MacroSheet), budget).Any()
                || InspectMutationPlanElements(workbook.PartsOfKind(ExcelPartKind.InternationalMacroSheet), budget).Any()) {
                throw new InvalidOperationException(
                    "Cannot edit rows in a workbook containing Excel 4.0 macro sheets because their formulas cannot yet be remapped safely.");
            }
            if (workbook.FirstPartOfKind(ExcelPartKind.WorkbookRevisionHeader).Exists) {
                budget?.Consume();
                throw new InvalidOperationException(
                    "Cannot edit rows while legacy workbook revision tracking is present because revision-log references cannot yet be remapped safely.");
            }
        }

        private static IEnumerable<OfficeXmlNode> StructuralWorksheetMarkup(OfficeXmlNode root, string name) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode child in root.Children()) {
                if (child.Is(spreadsheet, "sheetData") || child.IsExtensionMarkup()) continue;
                if (child.Is(spreadsheet, name)) yield return child;
                foreach (OfficeXmlNode descendant in child.ContentDescendants(spreadsheet, name)) yield return descendant;
            }
        }

        private bool ContainsUnsupportedVmlFormControl(
            IEnumerable<ExcelPartRef> vmlParts,
            MutationPlanScanBudget? budget = null) {
            XNamespace excelNamespace = "urn:schemas-microsoft-com:office:excel";
            foreach (ExcelPartRef vmlPart in InspectMutationPlanElements(vmlParts, budget)) {
                XDocument document = ReadStructuralVml(vmlPart);
                foreach (XElement clientData in InspectMutationPlanElements(document.Descendants(), budget)
                    .Where(element => element.Name == excelNamespace + "ClientData")) {
                    string? objectType = clientData.Attribute("ObjectType")?.Value;
                    if (!string.Equals(objectType, "Note", StringComparison.OrdinalIgnoreCase)) return true;
                }
            }
            return false;
        }
    }
}
