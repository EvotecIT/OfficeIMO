using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal void CleanupCalculationArtifacts(bool save = true, ExcelCalculationCleanupPolicy policy = ExcelCalculationCleanupPolicy.PreserveExistingCalculationProperties) {
            if (TryEditOwnedPackage((package, workbookPartName) => {
                RemoveCalculationChain(package, workbookPartName);
                OfficeXmlNode workbook = ReadPartRoot(package, workbookPartName);
                ApplyCalculationCleanup(workbook, policy, () => OwnedWorkbookHasCellFormulas(package));
                return true;
            })) return;

            ExcelPartRef part = ExcelPartRef.Workbook(this);
            foreach ((string _, ExcelPartRef related) in part.Parts.Where(item => item.Part.RelationshipType == CalculationChainRelationshipType).ToArray()) {
                part.DeletePart(related);
            }

            ApplyCalculationCleanup(part.Root, policy, () => part.PartsOfKind(ExcelPartKind.Worksheet).Any(sheet =>
                HasCellFormulas(sheet.Root)));
            if (save) part.SaveRoot();
        }

        private static void ApplyCalculationCleanup(OfficeXmlNode workbook, ExcelCalculationCleanupPolicy policy, Func<bool> hasCellFormulas) {
            if (policy == ExcelCalculationCleanupPolicy.PreserveExistingCalculationProperties || !hasCellFormulas()) return;

            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode properties = workbook.Child(ns, "calcPr");
            if (policy == ExcelCalculationCleanupPolicy.RequestFullCalculationOnOpen) {
                if (properties.IsNone) {
                    properties = workbook.CreateElement(ns, "calcPr");
                    OpenXmlWorkbookElementOrder.InsertInOrder(workbook, properties);
                }
                properties.SetAttribute("calcId", "191029");
                properties.SetBooleanAttribute("fullCalcOnLoad", true);
                properties.SetBooleanAttribute("forceFullCalc", true);
            } else if (policy == ExcelCalculationCleanupPolicy.ClearAutomaticFullCalculationOnOpen && properties.Exists) {
                properties.SetBooleanAttribute("fullCalcOnLoad", null);
                properties.SetBooleanAttribute("forceFullCalc", null);
            }
        }

        private bool OwnedWorkbookHasCellFormulas(OfficeOpcEditablePackage package) {
            foreach (ExcelDeferredSheet sheet in _deferredWorkbook!.Sheets) {
                if (sheet.IsWorksheet && HasOwnedWorksheetFormulas(package, sheet.PartName)) return true;
            }
            return false;
        }

        private static bool HasOwnedWorksheetFormulas(OfficeOpcEditablePackage package, string partName) {
            if (package.TryReadUnparsed(partName, out OfficeXmlPullReader reader, out OfficePooledBytes unparsed)) {
                using (unparsed) return HasFormulas(reader);
            }

            using OfficePooledBytes parsed = package.ReadPart(partName, serializeParsedXml: true);
            return HasFormulas(new OfficeXmlPullReader(parsed.Array, parsed.Length));
        }

        private static bool HasFormulas(OfficeXmlPullReader reader) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                string? expected = reader.Depth switch {
                    1 => "worksheet",
                    2 => "sheetData",
                    3 => "row",
                    4 => "c",
                    5 => "f",
                    _ => null
                };
                if (expected == null || !reader.IsElement(ns, expected)) reader.SkipElement();
                else if (reader.Depth == 5) return true;
            }
            return false;
        }

        private static bool HasCellFormulas(OfficeXmlNode worksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode data in worksheet.Children(ns, "sheetData")) {
                foreach (OfficeXmlNode row in data.Children(ns, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(ns, "c")) {
                        if (cell.Child(ns, "f").Exists) return true;
                    }
                }
            }
            return false;
        }
    }
}
