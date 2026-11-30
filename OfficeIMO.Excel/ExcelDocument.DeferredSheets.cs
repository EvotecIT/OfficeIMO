using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Worksheets added to a loaded workbook that has not opened its SDK package.</summary>
    public partial class ExcelDocument {
        private const string SpreadsheetMainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string WorksheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
        private const string NewWorksheetXml = "<?xml version=\"1.0\" encoding=\"utf-8\"?><x:worksheet xmlns:x=\"" + SpreadsheetMainNamespace
            + "\"><x:sheetViews><x:sheetView workbookViewId=\"0\" /></x:sheetViews><x:sheetData /></x:worksheet>";

        /// <summary>
        /// Adds a worksheet to the package of a workbook that has not opened its SDK package, as the model adds one: a
        /// part holding the default sheet view and an empty grid, its relationship, and the workbook's sheet entry.
        /// </summary>
        private ExcelSheet AddDeferredSheet(string name, byte[]? worksheetBytes = null, string? visibility = null,
            int copiedSharedReferences = 0) => WithDeferredOpenGate(() => {
            ExcelDeferredWorkbook workbook = _deferredWorkbook!;
            if (name.Length == 0) name = "Sheet1";
            System.Xml.XmlConvert.VerifyXmlChars(name);
            uint sheetId = 1U;
            foreach (var existing in id) sheetId = Math.Max(sheetId, existing.Value + 1U);
            ExcelDeferredSheet? entry = null;
            if (!TryEditOwnedPackage((package, workbookPartName) => {
                if (copiedSharedReferences > 0) AddCopiedSharedStringReferences(package, workbookPartName, copiedSharedReferences);
                OfficeXmlTree tree = package.GetXml(workbookPartName);
                int sheets = tree.FindChild(tree.Root, OfficeXmlNamespaces.SpreadsheetML, "sheets");
                if (sheets == OfficeXmlTree.NoNode) {
                    // A new empty workbook starts with a default view.
                    if (tree.FirstChildOf(tree.Root) == OfficeXmlTree.NoNode) {
                        int views = tree.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "bookViews");
                        tree.Append(views, tree.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "workbookView"));
                        tree.Append(tree.Root, views);
                    }
                    sheets = tree.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "sheets");
                    OpenXmlWorkbookElementOrder.InsertInOrder(new OfficeXmlNode(tree, tree.Root), new OfficeXmlNode(tree, sheets));
                }
                int number = workbook.Sheets.Count + 1;
                string directory = workbook.WorkbookPartName.Substring(0, workbook.WorkbookPartName.LastIndexOf('/') + 1);
                while (package.PartExists(directory + "worksheets/sheet" + number.ToString(CultureInfo.InvariantCulture) + ".xml")) number++;
                string partName = directory + "worksheets/sheet" + number.ToString(CultureInfo.InvariantCulture) + ".xml";
                package.CreateBinaryPart(partName, WorksheetContentType, worksheetBytes ?? Encoding.UTF8.GetBytes(_deferredCreated ? CreatedWorksheetXml : NewWorksheetXml));
                string relationshipId = package.AddRelationship(workbookPartName, WorksheetRelationshipType, partName.Substring(directory.Length));
                int sheet = tree.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "sheet");
                tree.SetAttribute(sheet, OfficeXmlNamespaces.None, "name", name);
                tree.SetAttribute(sheet, OfficeXmlNamespaces.None, "sheetId", sheetId.ToString(CultureInfo.InvariantCulture));
                tree.SetAttribute(sheet, OfficeXmlNamespaces.Relationships, "id", relationshipId);
                if (visibility != null) tree.SetAttribute(sheet, OfficeXmlNamespaces.None, "state", visibility);
                int extensions = tree.FindChild(sheets, OfficeXmlNamespaces.SpreadsheetML, "extLst");
                tree.InsertBefore(sheets, sheet, extensions);
                entry = new ExcelDeferredSheet(name, sheetId, relationshipId, partName, isWorksheet: true) { IsNewSheet = worksheetBytes == null && _deferredCreated };
                return true;
            }, canRewriteAsTabular: worksheetBytes == null)) throw new InvalidOperationException("The owned workbook is unavailable.");

            workbook.Sheets.Add(entry!);
            id.Add(sheetId);
            var created = new ExcelSheet(this, entry!);
            if (SheetCachingEnabled && !_sheetCacheDirty && _cachedSheets != null) {
                // The cache holds its own handle, as a rebuild would; both share the sheet's recorded changes.
                _cachedSheets.Add(new ExcelSheet(this, entry!));
            } else {
                _sheetCacheDirty = true;
            }
            return created;
        });

        /// <summary>The names of the workbook's sheets, read without the SDK while its package is not open.</summary>
        private IEnumerable<string> DeferredSheetNames() {
            foreach (ExcelDeferredSheet entry in _deferredWorkbook!.Sheets) yield return entry.Name;
        }
    }
}
