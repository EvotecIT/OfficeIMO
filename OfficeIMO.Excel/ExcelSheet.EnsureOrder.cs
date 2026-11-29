using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static readonly Dictionary<string, int> WorksheetElementRanks = new[] {
            "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
            "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate",
            "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations",
            "sparklineGroups", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter",
            "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "drawing",
            "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
            "webPublishItems", "tableParts", "pivotTableParts"
        }.Select((name, rank) => (name, rank)).ToDictionary(entry => entry.name, entry => entry.rank, StringComparer.Ordinal);

        /// <summary>Ensures worksheet elements appear in schema order before saving.</summary>
        internal void EnsureWorksheetElementOrder(bool save = true) {
            OfficeXmlNode worksheet = WorksheetGridRoot;
            int previous = -1;
            bool needsReorder = false;
            bool sawExtension = false;
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (IsWorksheetExtensionList(child)) {
                    sawExtension = true;
                    continue;
                }
                int rank = GetWorksheetElementRank(child);
                if (sawExtension || (rank >= 0 && rank < previous)) {
                    needsReorder = true;
                    break;
                }
                previous = rank;
            }
            if (!needsReorder) return;

            // Preserve each extension list's node and prefixes. Move later elements ahead
            // of the first extension before sorting so its old position does not split the schema order.
            OfficeXmlNode firstExtension = default;
            foreach (OfficeXmlNode child in worksheet.Children().ToList()) {
                if (IsWorksheetExtensionList(child)) {
                    if (firstExtension.IsNone) firstExtension = child;
                } else if (firstExtension.Exists) {
                    child.Remove();
                    worksheet.InsertBefore(child, firstExtension);
                }
            }

            var segment = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in worksheet.Children().ToList()) {
                if (GetWorksheetElementRank(child) >= 0) {
                    segment.Add(child);
                } else {
                    // Unknown elements and compatibility wrappers keep their position relative to their neighbors.
                    SortWorksheetSegment(worksheet, segment, child);
                }
            }
            SortWorksheetSegment(worksheet, segment, default);
            if (save) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
        }

        private static void SortWorksheetSegment(OfficeXmlNode worksheet, List<OfficeXmlNode> segment, OfficeXmlNode following) {
            int previous = -1;
            foreach (OfficeXmlNode child in segment) {
                int rank = GetWorksheetElementRank(child);
                if (rank < previous) {
                    OfficeXmlNode[] sorted = segment.OrderBy(GetWorksheetElementRank).ToArray();
                    foreach (OfficeXmlNode element in segment) element.Remove();
                    foreach (OfficeXmlNode element in sorted) worksheet.InsertBefore(element, following);
                    break;
                }
                previous = rank;
            }
            segment.Clear();
        }

        private static OfficeXmlNode InsertWorksheetElement(OfficeXmlNode worksheet, string name) {
            int rank = WorksheetElementRanks[name];
            OfficeXmlNode following = default;
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (IsWorksheetExtensionList(child) || GetWorksheetElementRank(child) > rank) {
                    following = child;
                    break;
                }
            }
            return worksheet.InsertBefore(worksheet.CreateElement(OfficeXmlNamespaces.SpreadsheetML, name), following);
        }

        private static bool IsWorksheetExtensionList(OfficeXmlNode node) =>
            node.Is(OfficeXmlNamespaces.SpreadsheetML, "extLst");

        private static int GetWorksheetElementRank(OfficeXmlNode child) {
            string name = child.LocalName;
            bool knownNamespace = name == "sparklineGroups" ? child.Is(Spreadsheet2010Namespace, name)
                : child.NamespaceId == OfficeXmlNamespaces.SpreadsheetML;
            return knownNamespace && WorksheetElementRanks.TryGetValue(name, out int rank) ? rank : -1;
        }
    }
}
