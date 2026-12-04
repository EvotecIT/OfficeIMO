using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal void CleanupWorkbookViewArtifacts(bool save = true) {
            if (IsPackageDeferred) {
                TryEditOwnedPackage((package, workbookPartName) => {
                    var views = _deferredWorkbook!.Sheets.Where(sheet => sheet.IsWorksheet)
                        .Select(sheet => ReadPartRoot(package, sheet.PartName)).ToArray();
                    return CleanupWorkbookViews(ReadPartRoot(package, workbookPartName), views, saveWorksheet: null).AnyChange;
                }, preserveCalculationChain: true);
                return;
            }

            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPartRef[] parts = workbook.PartsOfKind(ExcelPartKind.Worksheet).ToArray();
            OfficeXmlNode[] sheets = parts.Select(part => part.Root).ToArray();
            var result = CleanupWorkbookViews(workbook.Root, sheets, index => parts[index].SaveRoot());
            if (save && result.WorkbookChanged) workbook.SaveRoot();
        }

        private static (bool WorkbookChanged, bool AnyChange) CleanupWorkbookViews(OfficeXmlNode workbook, OfficeXmlNode[] sheets,
            Action<int>? saveWorksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            var worksheetViews = new OfficeXmlNode[sheets.Length];
            bool hasSheetViews = false;
            for (int index = 0; index < sheets.Length; index++) {
                if (sheets[index].IsNone) throw new InvalidOperationException("Worksheet is missing.");
                worksheetViews[index] = sheets[index].Child(ns, "sheetViews");
                hasSheetViews |= worksheetViews[index].Child(ns, "sheetView").Exists;
            }

            OfficeXmlNode views = workbook.Child(ns, "bookViews");
            bool workbookChanged = false;
            if (!hasSheetViews) {
                if (views.Exists && views.Child(ns, "workbookView").IsNone) {
                    views.Remove();
                    workbookChanged = true;
                }
                return (workbookChanged, workbookChanged);
            }

            if (views.Child(ns, "workbookView").IsNone) {
                GetOrCreatePrimaryWorkbookViewForActiveWorksheet(workbook);
                views = workbook.Child(ns, "bookViews");
                workbookChanged = true;
            }
            int workbookViewCount = views.Children(ns, "workbookView").Count;
            int sheetCount = workbook.Child(ns, "sheets").Children(ns, "sheet").Count;
            foreach (OfficeXmlNode view in views.Children(ns, "workbookView")) {
                if (sheetCount > 0 && view.UInt32Attribute("activeTab") >= sheetCount) {
                    view.SetUInt32Attribute("activeTab", (uint)(sheetCount - 1));
                    workbookChanged = true;
                }
            }

            bool anyChange = workbookChanged;
            for (int index = 0; index < worksheetViews.Length; index++) {
                bool changed = false;
                foreach (OfficeXmlNode view in worksheetViews[index].Children(ns, "sheetView")) {
                    uint? viewId = view.UInt32Attribute("workbookViewId");
                    if (viewId.HasValue && viewId.Value < workbookViewCount) continue;
                    view.SetUInt32Attribute("workbookViewId", 0U);
                    changed = true;
                }
                if (changed) saveWorksheet?.Invoke(index);
                anyChange |= changed;
            }
            return (workbookChanged, anyChange);
        }
    }
}
