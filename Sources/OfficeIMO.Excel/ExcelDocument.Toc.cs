using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int TocMarkup = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>
        /// Adds or refreshes a visually styled Table of Contents sheet with hyperlinks.
        /// </summary>
        /// <param name="sheetName">TOC sheet name.</param>
        /// <param name="placeFirst">Move TOC as the first sheet.</param>
        /// <param name="withHyperlinks">Create internal hyperlinks.</param>
        /// <param name="includeNamedRanges">Also list defined names in a dedicated column.</param>
        /// <param name="includeHiddenNamedRanges">When listing defined names, include ones marked Hidden.</param>
        /// <param name="rangeNameFilter">Optional filter to include only matching defined names.</param>
        /// <param name="styled">When true, renders a banner and a formatted table with AutoFilter.</param>
        [PowerForge.Fluent.FluentScope]
        public ExcelSheet AddTableOfContents(string sheetName = "TOC", bool placeFirst = true, bool withHyperlinks = true, bool includeNamedRanges = false, bool includeHiddenNamedRanges = false, Predicate<string>? rangeNameFilter = null, bool styled = true) {
            // Remove existing TOC sheet if present (recreate clean to avoid leftover elements)
            var existing = SheetNameLookup.FindByRequestedName(this.Sheets, sheetName);
            if (existing != null) {
                RemoveWorksheetCore(existing.Name, invalidateDirectReferences: false);
            }

            var toc = this.AddSheet(sheetName);
            string tocName = toc.Name;
            int r = 1;
            // Banner
            toc.Cell(r, 1).SetValue("Workbook Navigation"); toc.CellBold(r, 1, true); toc.CellBackground(r, 1, "#D9E1F2"); r++;
            toc.Cell(r++, 1).SetValue($"Generated: {System.DateTime.Now:yyyy-MM-dd HH:mm}");

            // Build a simple Hidden lookup for defined names only when we plan to list them.
            System.Collections.Generic.Dictionary<string, bool>? dnHiddenLookup = null;
            if (includeNamedRanges) {
                dnHiddenLookup = new System.Collections.Generic.Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
                OfficeXmlNode names = ExcelPartRef.Workbook(this).Root.Child(TocMarkup, "definedNames");
                foreach (OfficeXmlNode entry in names.Children(TocMarkup, "definedName")) {
                    string? name = entry.Attribute("name");
                    if (string.IsNullOrEmpty(name)) continue;
                    bool hidden = entry.BooleanAttribute("hidden") == true;
                    dnHiddenLookup[name!] = hidden || (dnHiddenLookup.TryGetValue(name!, out bool prior) && prior);
                }
            }

            // Header
            int headerRow = r;
            toc.Cell(headerRow, 1).SetValue("Sheet");
            toc.Cell(headerRow, 2).SetValue("Details");
            if (includeNamedRanges) toc.Cell(headerRow, 3).SetValue("Named Ranges");
            r++;

            var rowsStart = r;
            foreach (var sh in this.Sheets) {
                // Skip the TOC sheet itself; it will be moved to first anyway
                if (string.Equals(sh.Name, tocName, StringComparison.OrdinalIgnoreCase)) continue;

                if (withHyperlinks) toc.SetInternalLink(r, 1, sh, "A1", sh.Name); else toc.Cell(r, 1).SetValue(sh.Name);

                // Details: Used range and size
                string used = sh.GetUsedRangeA1();
                try {
                    var (r1, c1, r2, c2) = ExcelA1.ParseRange(used);
                    int rows = System.Math.Max(0, r2 - r1 + 1);
                    int cols = System.Math.Max(0, c2 - c1 + 1);
                    toc.Cell(r, 2).SetValue($"Used {used} ({rows}×{cols})");
                } catch { toc.Cell(r, 2).SetValue($"Used {used}"); }

                if (includeNamedRanges) {
                    var names = GetNamedRangeMap(sh);
                    var list = new System.Collections.Generic.List<string>();
                    foreach (var kv in names) {
                        var name = kv.Key;
                        if (string.IsNullOrEmpty(name)) continue;
                        if (rangeNameFilter != null && !rangeNameFilter(name)) continue;
                        if (dnHiddenLookup != null && dnHiddenLookup.TryGetValue(name!, out var isHidden) && isHidden && !includeHiddenNamedRanges) continue;
                        list.Add(name!);
                    }
                    string joined = list.Count == 0 ? "—" : string.Join(", ", list);
                    toc.Cell(r, 3).SetValue(joined);
                }
                r++;
            }
            int rowsEnd = r - 1;

            if (styled) {
                int endColumn = includeNamedRanges ? 3 : 2;
                if (rowsEnd >= rowsStart) {
                    string endCol = includeNamedRanges ? "C" : "B";
                    string tableRange = $"A{headerRow}:{endCol}{rowsEnd}";
                    toc.AddTable(tableRange, hasHeaderRow: true, name: "TOC_Items", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);
                } else {
                    // With no data rows there is no table to own the header appearance.
                    // Keep the styled contract explicit and readable for this empty state.
                    for (int column = 1; column <= endColumn; column++) {
                        toc.CellBold(headerRow, column, true);
                        toc.CellBackground(headerRow, column, "#F2F2F2");
                    }
                }
                try { toc.FreezeCore(headerRow, 0); } catch { }
                toc.AutoFitColumns();
            }
            if (placeFirst) MoveSheetToBeginning(tocName);

            // As a safety net, clean up any broken/duplicate defined names after sheet changes.
            RepairDefinedNames(save: true);
            return toc;
        }

        /// <summary>
        /// Adds a small back link to the TOC on each worksheet at the given cell (default A2).
        /// </summary>
        public IReadOnlyDictionary<ExcelSheet, ExcelHyperlinkInfo> AddBackLinksToToc(string tocSheetName = "TOC", int row = 2, int col = 1, string text = "← TOC") {
            var links = new Dictionary<ExcelSheet, ExcelHyperlinkInfo>();
            var tocSheet = SheetNameLookup.FindByRequestedName(this.Sheets, tocSheetName);
            string resolvedTocName = SheetNameLookup.ResolveExistingOrNormalizedOrRequested(this.Sheets, tocSheetName);
            foreach (var sh in this.Sheets) {
                if (string.Equals(sh.Name, resolvedTocName, StringComparison.OrdinalIgnoreCase)) continue;
                if (tocSheet != null)
                    sh.SetInternalLink(row, col, tocSheet, "A1", text);
                else
                    sh.SetInternalLink(row, col, SheetNameLookup.BuildInternalLocation(this.Sheets, tocSheetName, "A1", normalizeFallback: true), text);
                links.Add(sh, sh.GetHyperlinks()[ExcelA1.CellReference(row, col)]);
            }
            return new System.Collections.ObjectModel.ReadOnlyDictionary<ExcelSheet, ExcelHyperlinkInfo>(links);
        }

        private void MoveSheetToBeginning(string sheetName) {
            Locking.ExecuteWrite(EnsureLock(), () => {
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                OfficeXmlNode root = workbook.Root;
                OfficeXmlNode sheets = root.Child(TocMarkup, "sheets");
                List<OfficeXmlNode> tabs = GetWorkbookTabs(root);
                int oldIndex = SheetNameLookup.IndexOf(tabs, sheetName, static tab => tab.Attribute("name"));
                if (oldIndex <= 0) return;
                OfficeXmlNode target = tabs[oldIndex];

                target.Remove();
                sheets.InsertBefore(target, sheets.FirstChild);
                foreach (OfficeXmlNode name in root.Child(TocMarkup, "definedNames").Children(TocMarkup, "definedName")) {
                    if (name.UInt32Attribute("localSheetId") is not uint index) continue;
                    if (index == (uint)oldIndex) name.SetUInt32Attribute("localSheetId", 0U);
                    else if (index < (uint)oldIndex) name.SetUInt32Attribute("localSheetId", index + 1U);
                }

                workbook.SaveRoot();
                MarkSheetCacheDirty();
            });
        }

        /// <summary>
        /// Removes a worksheet by name, deleting its part and entry in the workbook.
        /// </summary>
        /// <param name="name">Name of the worksheet to remove.</param>
        /// <returns>True when a worksheet with that name was found and removed.</returns>
        public bool RemoveSheet(string name) => RemoveWorksheetCore(name, invalidateDirectReferences: true);

        private bool RemoveWorksheetCore(string sheetName, bool invalidateDirectReferences) {
            bool removed = false;
            Locking.ExecuteWrite(EnsureLock(), () => {
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                OfficeXmlNode root = workbook.Root;
                List<OfficeXmlNode> tabs = GetWorkbookTabs(root);
                int removedIndex = SheetNameLookup.IndexOf(tabs, sheetName, static item => item.Attribute("name"));
                if (removedIndex < 0) return;

                OfficeXmlNode tab = tabs[removedIndex];
                string? relationshipId = tab.Attribute(OfficeXmlNamespaces.Relationships, "id");
                ExcelPartRef part = string.IsNullOrEmpty(relationshipId) ? default : workbook.GetPartById(relationshipId!);
                if (part.Kind != ExcelPartKind.Worksheet) {
                    throw new InvalidDataException($"Worksheet '{sheetName}' has no valid package relationship.");
                }
                string actualName = tab.Attribute("name") ?? sheetName;
                ValidateOwnedChartDataSheetRemoval(actualName);
                removed = true;
                SourceLayout?.Rename(actualName, null);
                DisqualifyDirectDataSetFastSaveState();
                IReadOnlyList<uint> queryConnectionIds = GetWorksheetQueryConnectionIds(part);
                string[] removedTableAliases = part.PartsOfKind(ExcelPartKind.Table)
                    .SelectMany(table => new[] { table.Root.Attribute("name"), table.Root.Attribute("displayName") })
                    .Where(alias => !string.IsNullOrWhiteSpace(alias)).Select(alias => alias!)
                    .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();

                // Shared pivot caches and drawings are cleaned up under the same workbook write lock.
                if (workbook.Parts.Any(item => item.Part.Kind is ExcelPartKind.SlicerCache or ExcelPartKind.TimelineCache)) {
                    ExcelSheet removedSheet = GetWorksheetForPart(part);
                    using (Locking.EnterNoLockScope()) {
                        removedSheet.ApplyTransactionalMutation(_ => {
                            PreparePivotInteractionsForWorksheetRemoval(removedSheet.Name);
                            return 0;
                        }, new ExcelMutationPlanOptions(), System.Threading.CancellationToken.None);
                    }
                }

                UpdateFormulaReferencesAfterWorksheetRemoval(workbook, part, tabs, removedIndex, invalidateDirectReferences);
                tab.Remove();

                OfficeXmlNode definedNames = root.Child(TocMarkup, "definedNames");
                if (definedNames.Exists) {
                    foreach (OfficeXmlNode name in definedNames.Children(TocMarkup, "definedName").ToList()) {
                        if (name.UInt32Attribute("localSheetId") is not uint index) continue;
                        if (index == (uint)removedIndex) name.Remove();
                        else if (index > (uint)removedIndex) name.SetUInt32Attribute("localSheetId", index - 1U);
                    }
                    if (definedNames.Child(TocMarkup, "definedName").IsNone) definedNames.Remove();
                }

                // Workbook views refer to sheet positions, including any chart sheets.
                uint remainingTabs = (uint)(tabs.Count - 1);
                foreach (OfficeXmlNode view in root.Child(TocMarkup, "bookViews").Children(TocMarkup, "workbookView")) {
                    ReindexViewAfterWorksheetRemoval(view, "activeTab", (uint)removedIndex, remainingTabs);
                    ReindexViewAfterWorksheetRemoval(view, "firstSheet", (uint)removedIndex, remainingTabs);
                }
                MoveActiveTabsOffHiddenSheetsCore();

                workbook.DeletePart(part);
                foreach (string alias in removedTableAliases) RemoveReservedTableName(alias);
                CompleteOwnedChartDataSheetRemoval(actualName);
                RemoveUnusedAuthoredQueryConnections(queryConnectionIds);
                workbook.SaveRoot();
                MarkSheetCacheDirty();
                MarkRequiresSavePreflight();
            });
            return removed;
        }

        private static void ReindexViewAfterWorksheetRemoval(OfficeXmlNode view, string attribute, uint removedIndex, uint remainingTabs) {
            if (view.UInt32Attribute(attribute) is not uint index) return;
            if (index > removedIndex) view.SetUInt32Attribute(attribute, index - 1U);
            else if (remainingTabs > 0U && index >= remainingTabs) view.SetUInt32Attribute(attribute, remainingTabs - 1U);
        }
    }
}
