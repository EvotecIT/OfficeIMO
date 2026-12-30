using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Gets or sets the zero-based index of the worksheet that spreadsheet applications show when the workbook opens.
        /// </summary>
        /// <remarks>
        /// The index is relative to <see cref="Sheets"/>. Reads the first workbook view's <c>activeTab</c>
        /// in workbook-tab order: a missing value means the first tab, and a value past the last tab means
        /// the last tab. Returns -1 when there is no active worksheet, including when a preserved chartsheet
        /// or another non-worksheet tab is active.
        /// </remarks>
        public int ActiveSheetIndex {
            get => ExecuteReadAfterMaterializing(() => {
                List<ExcelSheet> sheets = GetSheetsForLockedOperation();
                return GetActiveWorksheetIndexForLockedOperation(sheets);
            });
            set => SetActiveWorksheet(value);
        }

        /// <summary>
        /// Gets or sets the worksheet that spreadsheet applications show when the workbook opens; null when the active tab is not a worksheet.
        /// </summary>
        /// <remarks>Uses the same <c>activeTab</c> resolution as <see cref="ActiveSheetIndex"/>. Returns null when there are no worksheets.</remarks>
        public ExcelSheet? ActiveSheet {
            get => ExecuteReadAfterMaterializing(() => {
                List<ExcelSheet> sheets = GetSheetsForLockedOperation();
                int index = GetActiveWorksheetIndexForLockedOperation(sheets);
                return index < 0 ? null : sheets[index];
            });
            set => SetActiveWorksheet(value ?? throw new ArgumentNullException(nameof(value)));
        }

        private const int ActiveWorksheetNamespace = OfficeXmlNamespaces.SpreadsheetML;

        private int GetActiveWorksheetIndexForLockedOperation(IReadOnlyList<ExcelSheet> worksheets) =>
            ReadWorkbookMarkup(workbook => FindActiveWorksheet(workbook, worksheets));

        private static int FindActiveWorksheet(OfficeXmlNode workbook, IReadOnlyList<ExcelSheet> worksheets) {
            List<OfficeXmlNode> tabs = GetWorkbookTabs(workbook);
            int? activeTab = GetActiveWorksheetIndex(workbook, tabs.Count);
            if (!activeTab.HasValue) return -1;

            string? relationshipId = tabs[activeTab.Value].Attribute(OfficeXmlNamespaces.Relationships, "id");
            if (string.IsNullOrEmpty(relationshipId)) return -1;
            for (int index = 0; index < worksheets.Count; index++) {
                if (string.Equals(GetActiveWorksheetRelationshipId(worksheets[index]), relationshipId, StringComparison.Ordinal)) return index;
            }
            return -1;
        }

        private static List<OfficeXmlNode> GetWorkbookTabs(OfficeXmlNode workbook) {
            var tabs = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode tab in workbook.Child(ActiveWorksheetNamespace, "sheets").Children(ActiveWorksheetNamespace, "sheet")) {
                tabs.Add(tab);
            }
            return tabs;
        }

        private static int? GetActiveWorksheetIndex(OfficeXmlNode workbook, int sheetCount) {
            if (sheetCount <= 0) return null;
            uint activeTab = workbook.Child(ActiveWorksheetNamespace, "bookViews").Child(ActiveWorksheetNamespace, "workbookView")
                .UInt32Attribute("activeTab") ?? 0U;
            return (int)Math.Min(activeTab, (uint)(sheetCount - 1));
        }

        private static string? GetActiveWorksheetRelationshipId(ExcelSheet sheet) =>
            sheet.DeferredEntry?.RelationshipId ?? sheet.SheetEntryMarkup.Attribute(OfficeXmlNamespaces.Relationships, "id");

        /// <summary>
        /// Sets the worksheet that spreadsheet applications should show when the workbook opens.
        /// </summary>
        /// <param name="sheetName">Worksheet name.</param>
        internal void SetActiveWorksheet(string sheetName) {
            SetActiveWorksheet(GetSheet(sheetName));
        }

        /// <summary>
        /// Sets the worksheet that spreadsheet applications should show when the workbook opens.
        /// </summary>
        /// <param name="sheetIndex">Zero-based worksheet index.</param>
        internal void SetActiveWorksheet(int sheetIndex) {
            var sheets = Sheets;
            if (sheetIndex < 0 || sheetIndex >= sheets.Count) {
                throw new ArgumentOutOfRangeException(nameof(sheetIndex), $"Index {sheetIndex.ToString(CultureInfo.InvariantCulture)} is out of range (0..{(sheets.Count - 1).ToString(CultureInfo.InvariantCulture)}).");
            }

            SetActiveWorksheet(sheets[sheetIndex]);
        }

        /// <summary>
        /// Sets the worksheet that spreadsheet applications should show when the workbook opens.
        /// </summary>
        /// <param name="sheet">Worksheet to activate.</param>
        internal void SetActiveWorksheet(ExcelSheet sheet) {
            ArgumentNullException.ThrowIfNull(sheet);

            if (!ReferenceEquals(sheet.Document, this)) {
                throw new ArgumentException("Worksheet must belong to this workbook.", nameof(sheet));
            }

            Locking.ExecuteWrite(EnsureLock(), () => {
                if (!IsPackageDeferred) MaterializeDeferredDataSetImport();
                if (sheet.DeferredEntry is { } entry && TryEditOwnedPackage((package, workbookPartName) => {
                    ApplyActiveWorksheet(ReadPartRoot(package, workbookPartName),
                        tab => tab.Attribute(OfficeXmlNamespaces.Relationships, "id") == entry.RelationshipId
                            && tab.UInt32Attribute("sheetId") == entry.SheetId, id => {
                        string? partName = package.GetRelationshipTarget(workbookPartName, id);
                        if (partName == null) return default;
                        if (string.Equals(package.GetContentType(partName), ChartsheetContentType, StringComparison.OrdinalIgnoreCase)) return SelectedChartSheet(ReadPartRoot(package, partName));
                        if (!string.Equals(package.GetContentType(partName), WorksheetContentType, StringComparison.OrdinalIgnoreCase)) return default;
                        return ReadPartRoot(package, partName);
                    });
                    return true;
                }, preserveCalculationChain: true)) return;

                ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
                var updatedWorksheets = new List<ExcelPartRef>();
                OfficeXmlNode sheetElement = sheet.SheetEntryMarkup;
                ApplyActiveWorksheet(workbookPart.Root, tab => tab.Equals(sheetElement), id => {
                    ExcelPartRef part = workbookPart.GetPartById(id);
                    if (part.Kind is not (ExcelPartKind.Worksheet or ExcelPartKind.Chartsheet)) return default;
                    OfficeXmlNode worksheet = part.Kind == ExcelPartKind.Chartsheet ? SelectedChartSheet(part.Root) : part.Root;
                    if (worksheet.IsNone && part.Kind == ExcelPartKind.Chartsheet) return default;
                    if (worksheet.IsNone) throw new InvalidOperationException("Worksheet is missing.");
                    updatedWorksheets.Add(part);
                    return worksheet;
                });
                foreach (ExcelPartRef part in updatedWorksheets) part.SaveRoot();
                workbookPart.SaveRoot();
                MarkPackageDirty();
            });
        }

        private const string ChartsheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml";

        // Only a selected chart sheet changes: left selected, it would form a group with the new active tab.
        private static OfficeXmlNode SelectedChartSheet(OfficeXmlNode chartSheet) =>
            chartSheet.Child(ActiveWorksheetNamespace, "sheetViews").Child(ActiveWorksheetNamespace, "sheetView").Attribute("tabSelected") is "1" or "true" ? chartSheet : default;

        private static void ApplyActiveWorksheet(OfficeXmlNode workbook, Predicate<OfficeXmlNode> isActive, Func<string, OfficeXmlNode> getWorksheet) {
            if (workbook.Child(ActiveWorksheetNamespace, "sheets").IsNone)
                throw new InvalidOperationException("Workbook sheets collection is missing.");
            List<OfficeXmlNode> tabs = GetWorkbookTabs(workbook);
            int activeIndex = tabs.FindIndex(isActive);
            if (activeIndex < 0) throw new ArgumentException("Worksheet not found in workbook.", "sheet");
            if (tabs[activeIndex].Attribute("state") is "hidden" or "veryHidden")
                throw new InvalidOperationException("A hidden worksheet cannot be the active worksheet.");

            OfficeXmlNode view = GetOrCreatePrimaryWorkbookViewForActiveWorksheet(workbook);
            view.SetUInt32Attribute("activeTab", (uint)activeIndex);
            view.SetUInt32Attribute("firstSheet", (uint)activeIndex);

            for (int index = 0; index < tabs.Count; index++) {
                string? id = tabs[index].Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (id == null) continue;
                OfficeXmlNode worksheet = getWorksheet(id);
                if (worksheet.IsNone) continue;
                OfficeXmlNode sheetView = GetOrCreatePrimarySheetViewForActiveWorksheet(worksheet);
                if (!sheetView.HasAttribute("workbookViewId")) sheetView.SetUInt32Attribute("workbookViewId", 0U);
                sheetView.SetBooleanAttribute("tabSelected", index == activeIndex);
            }
        }

        private static OfficeXmlNode GetOrCreatePrimaryWorkbookViewForActiveWorksheet(OfficeXmlNode workbook) {
            OfficeXmlNode views = workbook.Child(ActiveWorksheetNamespace, "bookViews");
            if (views.IsNone) {
                views = workbook.CreateElement(ActiveWorksheetNamespace, "bookViews");
                OpenXmlWorkbookElementOrder.InsertInOrder(workbook, views);
            }
            OfficeXmlNode view = views.Child(ActiveWorksheetNamespace, "workbookView");
            return view.Exists ? view : views.InsertBefore(views.CreateElement(ActiveWorksheetNamespace, "workbookView"),
                views.Child(ActiveWorksheetNamespace, "extLst"));
        }

        private static OfficeXmlNode GetOrCreatePrimarySheetViewForActiveWorksheet(OfficeXmlNode worksheet) {
            OfficeXmlNode views = worksheet.Child(ActiveWorksheetNamespace, "sheetViews");
            if (views.IsNone) {
                OfficeXmlNode preceding = worksheet.Child(ActiveWorksheetNamespace, "dimension");
                if (preceding.IsNone) preceding = worksheet.Child(ActiveWorksheetNamespace, "sheetPr");
                OfficeXmlNode next = preceding.Exists ? preceding.NextSibling : worksheet.FirstChild;
                views = worksheet.InsertBefore(worksheet.CreateElement(ActiveWorksheetNamespace, "sheetViews"), next);
            }
            OfficeXmlNode view = views.Child(ActiveWorksheetNamespace, "sheetView");
            return view.Exists ? view : views.InsertBefore(views.CreateElement(ActiveWorksheetNamespace, "sheetView"),
                views.Child(ActiveWorksheetNamespace, "extLst"));
        }
    }
}
