using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Projection;

/// <summary>Keeps projected sheet metadata attached to native tab identities through structure edits.</summary>
internal static partial class LegacyXlsWorkbookProjector {
        private static void ProjectCodeNames(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            if (!string.IsNullOrWhiteSpace(workbook.CodeName)) {
                GetOrCreateWorkbookProperties(ExcelPartRef.Workbook(document).Root).SetAttribute("codeName", workbook.CodeName);
            }

            var targets = document.Sheets.ToDictionary(sheet => sheet.Name, StringComparer.OrdinalIgnoreCase);
            foreach (var source in workbook.Worksheets) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!targets.TryGetValue(source.Name, out var target)) continue;
                string? codeName = source.CodeName;
                if (string.IsNullOrWhiteSpace(codeName)) {
                    continue;
                }

                OfficeXmlNode worksheet = ExcelPartRef.Worksheet(target).Root;
                OfficeXmlNode properties = worksheet.Child(Main, "sheetPr");
                if (properties.IsNone) {
                    OfficeXmlNode dimension = worksheet.Child(Main, "dimension");
                    properties = worksheet.InsertBefore(worksheet.CreateElement(Main, "sheetPr"),
                        dimension.Exists ? dimension : worksheet.FirstChild);
                }

                properties.SetAttribute("codeName", codeName);
            }
        }

        private static void ProjectSheetTabIds(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            IReadOnlyList<ushort>? tabIds = workbook.SheetTabIds?.TabIds;
            if (tabIds == null) {
                return;
            }

            var uniqueTabIds = new HashSet<ushort>();
            foreach (ushort tabId in tabIds) {
                cancellationToken.ThrowIfCancellationRequested();
                if (tabId == 0 || !uniqueTabIds.Add(tabId)) {
                    return;
                }
            }

            OfficeXmlNode sheets = ExcelPartRef.Workbook(document).Root.Child(Main, "sheets");
            List<OfficeXmlNode> entries = sheets.Children(Main, "sheet").ToList();
            if (entries.Count != tabIds.Count) {
                return;
            }

            for (int i = 0; i < entries.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                entries[i].SetUInt32Attribute("sheetId", tabIds[i]);
            }
        }

        private static void ProjectWorkbookWindow(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            if (workbook.Windows.Count == 0) {
                return;
            }

            LegacyXlsWorkbookWindow window = workbook.Windows[0];
            var ordered = EnumerateSheetsInWorkbookOrder(workbook, cancellationToken);
            var projectedTabByNativeIndex = new Dictionary<int, int>();
            for (int index = 0; index < ordered.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (workbook.NativeSheetOrder.TryGetValue(ordered[index].StreamOffset, out int nativeIndex) &&
                    !projectedTabByNativeIndex.ContainsKey(nativeIndex))
                    projectedTabByNativeIndex.Add(nativeIndex, index);
            }
            int active = MapNativeTab(projectedTabByNativeIndex, window.ActiveSheetIndex);
            // A damaged workbook can name a sheet the projection did not create under that name.
            if (active < ordered.Count && ordered[active].Worksheet is { Visibility: 0, Name: string activeName }
                && document.Sheets.Any(sheet => string.Equals(sheet.Name, activeName, StringComparison.Ordinal)))
                document.SetActiveWorksheet(activeName);

            OfficeXmlNode root = ExcelPartRef.Workbook(document).Root;
            OfficeXmlNode workbookViews = root.Child(Main, "bookViews");
            if (workbookViews.IsNone) {
                workbookViews = root.CreateElement(Main, "bookViews");
                OpenXmlWorkbookElementOrder.InsertInOrder(root, workbookViews);
            }

            OfficeXmlNode existing = workbookViews.Child(Main, "workbookView");
            while (existing.Exists) {
                OfficeXmlNode next = existing.NextSiblingNamed(Main, "workbookView");
                existing.Remove();
                existing = next;
            }
            foreach (LegacyXlsWorkbookWindow legacyWindow in workbook.Windows) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode workbookView = workbookViews.Append(workbookViews.CreateElement(Main, "workbookView"));
                ProjectWorkbookWindowView(legacyWindow, workbookView, projectedTabByNativeIndex);
            }
        }

        private static void ProjectWorkbookWindowView(LegacyXlsWorkbookWindow window, OfficeXmlNode view,
            IReadOnlyDictionary<int, int> projectedTabByNativeIndex) {
            view.SetInt32Attribute("xWindow", window.HorizontalPositionTwips);
            view.SetInt32Attribute("yWindow", window.VerticalPositionTwips);
            view.SetUInt32Attribute("windowWidth", (uint)Math.Max(0, (int)window.WidthTwips));
            view.SetUInt32Attribute("windowHeight", (uint)Math.Max(0, (int)window.HeightTwips));
            view.SetAttribute("visibility", window.VeryHidden ? "veryHidden" : window.Hidden ? "hidden" : "visible");
            view.SetBooleanAttribute("minimized", window.Minimized);
            view.SetUInt32Attribute("activeTab", (uint)MapNativeTab(projectedTabByNativeIndex, window.ActiveSheetIndex));
            view.SetUInt32Attribute("firstSheet", (uint)MapNativeTab(projectedTabByNativeIndex, window.FirstVisibleSheetTabIndex));
            view.SetBooleanAttribute("showHorizontalScroll", window.HorizontalScrollBarVisible);
            view.SetBooleanAttribute("showVerticalScroll", window.VerticalScrollBarVisible);
            view.SetBooleanAttribute("showSheetTabs", window.SheetTabsVisible);
            view.SetUInt32Attribute("tabRatio", window.SheetTabRatio);
        }

        private static int MapNativeTab(IReadOnlyDictionary<int, int> projectedTabByNativeIndex, int nativeIndex) =>
            projectedTabByNativeIndex.TryGetValue(nativeIndex, out int projectedIndex) ? projectedIndex : 0;

        private static void ProjectAutoFilters(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            IReadOnlyDictionary<int, int> worksheetIndexByProjectedSheetIndex =
                CreateWorksheetIndexByProjectedSheetIndex(workbook, cancellationToken);
            var targets = document.Sheets.Select((sheet, index) => (sheet, index)).ToDictionary(item => item.sheet.Name, StringComparer.OrdinalIgnoreCase);
            foreach (var legacySheet in workbook.Worksheets) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!targets.TryGetValue(legacySheet.Name, out var target)) continue;
                if (legacySheet.AutoFilterCriteria.Count == 0) {
                    continue;
                }

                ExcelSheet sheet = target.sheet;
                if (!TryGetAutoFilterRange(
                    workbook,
                    sheet,
                    target.index,
                    worksheetIndexByProjectedSheetIndex,
                    cancellationToken,
                    out string autoFilterRange)) {
                    continue;
                }

                LegacyXlsAutoFilterProjector.Project(sheet, autoFilterRange, legacySheet.AutoFilterCriteria);
            }
        }

}
