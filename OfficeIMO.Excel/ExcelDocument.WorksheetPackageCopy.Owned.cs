using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Copies a worksheet that only refers to shared data inside the same workbook.</summary>
        private ExcelSheet? TryCopyOwnedWorksheet(ExcelSheet source, string name, ExcelSheetNameValidationMode validationMode) {
            return Locking.ExecuteWrite<ExcelSheet?>(EnsureLock(), () => {
                if (source.DeferredEntry is not { } entry || SourceFormat != ExcelFileFormat.Xlsx
                    || HasRecordedDeferredCellEdits()) return null;
                if (!TryReadOwnedPackage<(byte[]? Xml, string? Visibility)>((package, workbook) => {
                    if (!workbook.Sheets.Contains(entry)
                        || !package.PartExists(entry.PartName)
                        || package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(entry.PartName))) {
                        return default;
                    }

                    const int ns = OfficeXmlNamespaces.SpreadsheetML;
                    OfficeXmlNode root = ReadPartRoot(package, workbook.WorkbookPartName);
                    if (root.Child(ns, "definedNames").Child(ns, "definedName").Exists) return default;

                    OfficeXmlNode worksheet = ReadPartRoot(package, entry.PartName);
                    if (!CanCopyOwnedWorksheet(worksheet)) return default;

                    string? visibility = null;
                    foreach (OfficeXmlNode tab in root.Child(ns, "sheets").Children(ns, "sheet")) {
                        if (tab.Attribute(OfficeXmlNamespaces.Relationships, "id") != entry.RelationshipId) continue;
                        if (IsHiddenTab(tab)) visibility = tab.Attribute("state");
                        break;
                    }

                    return (Xml: (byte[]?)package.ReadPartBytes(entry.PartName), Visibility: visibility);
                }, out var copy) || copy.Xml == null) return null;

                EnsureSheetCacheInitialized(_lock);
                string validated = ValidateOrSanitizeSheetName(name, validationMode, currentSheetName: null);
                ExcelSheet copied = AddDeferredSheet(validated, copy.Xml, copy.Visibility);
                EnsureVisibleActiveWorksheetAfterCopy(copied);
                return copied;
            });
        }

        private static bool CanCopyOwnedWorksheet(OfficeXmlNode worksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            if (!worksheet.Is(ns, "worksheet")) return false;
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (child.NamespaceId != ns || child.LocalName is not ("sheetPr" or "dimension" or "sheetViews"
                    or "sheetFormatPr" or "cols" or "sheetData" or "sheetProtection" or "mergeCells" or "printOptions"
                    or "pageMargins" or "pageSetup" or "headerFooter" or "rowBreaks" or "colBreaks")) return false;
            }
            foreach (OfficeXmlNode data in worksheet.Children(ns, "sheetData")) {
                foreach (OfficeXmlNode row in data.Children(ns, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(ns, "c")) {
                        if (cell.Child(ns, "f").Exists || cell.Attribute("cm") != null || cell.Attribute("vm") != null) return false;
                    }
                }
            }
            return true;
        }
    }
}
