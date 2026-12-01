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
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            if (FindOutOfOrderWorksheetElement(worksheet) == null) return;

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

            SortRankedWorksheetElements(worksheet);
            if (save) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
        }

        internal static string? FindOutOfOrderWorksheetElement(OfficeXmlNode worksheet) {
            int previous = -1;
            bool sawExtension = false;
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (IsWorksheetExtensionList(child)) {
                    sawExtension = true;
                    continue;
                }
                int rank = GetWorksheetElementRank(child);
                if (sawExtension || rank >= 0 && rank < previous) return child.LocalName;
                if (rank >= 0) previous = rank;
            }
            return null;
        }

        private static void SortRankedWorksheetElements(OfficeXmlNode worksheet) {
            var children = worksheet.Children().ToList().Select(node => (Node: node, Rank: GetWorksheetElementRank(node))).ToArray();
            OfficeXmlNode[] ranked = children.Where(child => child.Rank >= 0).Select(child => child.Node).ToArray();
            OfficeXmlNode[] sorted = children.Where(child => child.Rank >= 0).OrderBy(child => child.Rank)
                .Select(child => child.Node).ToArray();
            if (ranked.SequenceEqual(sorted)) return;

            // The unranked nodes stay attached and retain their slots. Known elements and
            // ranked compatibility wrappers can cross those slots to restore schema order.
            foreach (OfficeXmlNode node in ranked) node.Remove();
            OfficeXmlNode following = default;
            int remaining = sorted.Length;
            for (int index = children.Length - 1; index >= 0; index--) {
                var child = children[index];
                following = child.Rank < 0 ? child.Node : worksheet.InsertBefore(sorted[--remaining], following);
            }
        }

        internal static OfficeXmlNode InsertWorksheetElement(OfficeXmlNode worksheet, string name) {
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

        private static int GetWorksheetElementRank(OfficeXmlNode child, int compatibilityDepth = 0) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            if (child.Is(mc, "AlternateContent")) {
                if (compatibilityDepth == 32) return -1;
                OfficeXmlNode branch = GetWorksheetCompatibilityBranch(child);
                foreach (OfficeXmlNode element in branch.Children()) {
                    int branchRank = GetWorksheetElementRank(element, compatibilityDepth + 1);
                    if (branchRank >= 0) return branchRank;
                }
                return -1;
            }

            if (compatibilityDepth > 0 && IsWorksheetExtensionList(child)) return WorksheetElementRanks.Count;
            string name = child.LocalName;
            bool knownNamespace = name == "sparklineGroups" ? child.Is(Spreadsheet2010Namespace, name)
                : child.NamespaceId == OfficeXmlNamespaces.SpreadsheetML;
            return knownNamespace && WorksheetElementRanks.TryGetValue(name, out int rank) ? rank : -1;
        }

        internal static OfficeXmlNode GetWorksheetCompatibilityBranch(OfficeXmlNode wrapper,
            OfficeOpenXmlFileFormatVersion target = OfficeOpenXmlFileFormatVersion.Office2013) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            foreach (OfficeXmlNode choice in wrapper.Children(mc, "Choice")) {
                string? requires = choice.Attribute("Requires");
                if (string.IsNullOrWhiteSpace(requires)) continue;
                string[] prefixes = requires!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                if (prefixes.Length > 0 && prefixes.All(prefix => IsWorksheetCompatibilityNamespace(choice, prefix, target))) {
                    return choice;
                }
            }
            return wrapper.Child(mc, "Fallback");
        }

        private static bool IsWorksheetCompatibilityNamespace(OfficeXmlNode choice, string prefix, OfficeOpenXmlFileFormatVersion target) {
            for (OfficeXmlNode scope = choice; scope.Exists; scope = scope.Parent) {
                if (scope.Attribute(OfficeXmlNamespaces.Xmlns, prefix) is not string uri) continue;
                if (OfficeXmlNamespaces.TryGetKnownId(uri, out int id) && OfficeXmlNamespaces.IsEcma376(id)) return true;
                return uri switch {
                    Spreadsheet2010Namespace or "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"
                        => target >= OfficeOpenXmlFileFormatVersion.Office2010,
                    "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
                        or "http://schemas.microsoft.com/office/spreadsheetml/2011/1/main"
                        => target >= OfficeOpenXmlFileFormatVersion.Office2013,
                    "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
                        or "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
                        or "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"
                        => target >= OfficeOpenXmlFileFormatVersion.Office2016,
                    _ => false
                };
            }
            return false;
        }
    }
}
