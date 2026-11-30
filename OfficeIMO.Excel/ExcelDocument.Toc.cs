using OfficeIMO.Excel.OpenXml;
namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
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
        public ExcelSheet AddTableOfContents(string sheetName = "TOC", bool placeFirst = true, bool withHyperlinks = true, bool includeNamedRanges = false, bool includeHiddenNamedRanges = false, Predicate<string>? rangeNameFilter = null, bool styled = true) {
            // Remove existing TOC sheet if present (recreate clean to avoid leftover elements)
            var existing = SheetNameLookup.FindByRequestedName(this.Sheets, sheetName);
            if (existing != null) {
                RemoveWorksheet(existing.Name);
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
                var dnRoot = WorkbookRoot.DefinedNames;
                if (dnRoot != null) {
                    foreach (var d in dnRoot.Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>()) {
                        var name = d.Name?.Value;
                        if (string.IsNullOrEmpty(name)) continue;
                        bool hidden = d.Hidden?.Value ?? false;
                        if (dnHiddenLookup.TryGetValue(name!, out var prior)) dnHiddenLookup[name!] = prior || hidden; else dnHiddenLookup[name!] = hidden;
                    }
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
                    var names = GetAllNamedRanges(sh);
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
                    toc.AddTable(tableRange, hasHeader: true, name: "TOC_Items", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);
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
                var wb = WorkbookRoot;
                var sheets = wb.Sheets;
                if (sheets == null) return;

                var all = sheets.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().ToList();
                var target = SheetNameLookup.FindByRequestedName(all, sheetName, static tab => tab.Name?.Value);
                if (target == null) return;

                int oldIdx = all.IndexOf(target);
                if (oldIdx <= 0) {
                    // Already first or not found
                    return;
                }

                // Reorder sheet nodes
                target.Remove();
                sheets.InsertAt(target, 0);

                // Adjust LocalSheetId for all defined names to reflect new sheet positions
                var definedNames = wb.DefinedNames;
                if (definedNames != null) {
                    foreach (var dn in definedNames.Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>()) {
                        if (dn.LocalSheetId == null) continue;
                        uint v = dn.LocalSheetId.Value;
                        if (v == (uint)oldIdx) dn.LocalSheetId = 0u; // moved sheet
                        else if (v < (uint)oldIdx) dn.LocalSheetId = v + 1; // sheets that were before moved one shift right
                        // v > oldIdx unchanged
                    }
                }

                wb.Save();
                MarkSheetCacheDirty();
            });
        }

        /// <summary>
        /// Removes a worksheet by name, deleting its part and entry in the workbook.
        /// </summary>
        public void RemoveWorksheet(string sheetName) {
            Locking.ExecuteWrite(EnsureLock(), () => {
                var wb = WorkbookRoot;
                var sheets = wb.Sheets;
                if (sheets == null) return;
                var all = sheets.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().ToList();
                var sheet = SheetNameLookup.FindByRequestedName(all, sheetName, static tab => tab.Name?.Value);
                if (sheet == null) return;

                int removedIdx = all.IndexOf(sheet);
                var relId = sheet.Id?.Value;
                DocumentFormat.OpenXml.Packaging.WorksheetPart? part = null;
                if (!string.IsNullOrEmpty(relId)) {
                    try {
                        part = _workBookPart.GetPartById(relId!) as DocumentFormat.OpenXml.Packaging.WorksheetPart;
                    } catch (ArgumentOutOfRangeException exception) {
                        throw new InvalidDataException(
                            $"Worksheet '{sheetName}' has no valid package relationship.",
                            exception);
                    }
                }
                if (part == null) {
                    throw new InvalidDataException($"Worksheet '{sheetName}' has no valid package relationship.");
                }
                ValidateOwnedChartDataSheetRemoval(sheet.Name?.Value ?? sheetName);
                DisqualifyDirectDataSetFastSaveState();
                IReadOnlyList<uint> queryConnectionIds = GetWorksheetQueryConnectionIds(ExcelPartRef.FromSdk(part));
                string[] removedTableAliases = part.TableDefinitionParts
                    .SelectMany(table => new[] { table.Table?.Name?.Value, table.Table?.DisplayName?.Value })
                    .Where(alias => !string.IsNullOrWhiteSpace(alias)).Select(alias => alias!)
                    .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();

                // The cleanup may touch shared caches, other worksheets, and drawings. Keep it
                // under the same workbook write lock and one rollback boundary as the removal.
                if (WorkbookPartRoot.SlicerCacheParts.Any() || WorkbookPartRoot.TimeLineCacheParts.Any()) {
                    var removedSheet = new ExcelSheet(this, _spreadSheetDocument, sheet, registerSheetWrapper: false);
                    using (Locking.EnterNoLockScope()) {
                        removedSheet.ApplyTransactionalMutation(_ => {
                            PreparePivotInteractionsForWorksheetRemoval(removedSheet.Name);
                            return 0;
                        }, new ExcelMutationPlanOptions(), System.Threading.CancellationToken.None);
                    }
                }

                sheet.Remove();

                // Clean up defined names scoped to the removed sheet, and reindex others after the removal
                var definedNames = wb.DefinedNames;
                if (definedNames != null) {
                    foreach (var dn in definedNames.Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>().ToList()) {
                        if (dn.LocalSheetId == null) continue;
                        uint v = dn.LocalSheetId.Value;
                        if (v == (uint)removedIdx) {
                            // Remove names that belonged to the deleted sheet to avoid Excel repair
                            dn.Remove();
                        } else if (v > (uint)removedIdx) {
                            // Shift indices down so names remain attached to the same logical sheet
                            dn.LocalSheetId = v - 1;
                        }
                    }
                    if (!definedNames.Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>().Any()) {
                        wb.DefinedNames = null;
                    }
                }

                // Workbook views name tabs by position: keep them on the same sheets, and off a hidden one.
                int remainingTabs = all.Count - 1;
                foreach (var view in wb.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.BookViews>()?.Elements<DocumentFormat.OpenXml.Spreadsheet.WorkbookView>() ?? Enumerable.Empty<DocumentFormat.OpenXml.Spreadsheet.WorkbookView>()) {
                    if (view.ActiveTab?.Value > (uint)removedIdx) view.ActiveTab = view.ActiveTab.Value - 1;
                    else if (remainingTabs > 0 && view.ActiveTab?.Value >= (uint)remainingTabs) view.ActiveTab = (uint)(remainingTabs - 1);
                    if (view.FirstSheet?.Value > (uint)removedIdx) view.FirstSheet = view.FirstSheet.Value - 1;
                    else if (remainingTabs > 0 && view.FirstSheet?.Value >= (uint)remainingTabs) view.FirstSheet = (uint)(remainingTabs - 1);
                }
                MoveActiveTabsOffHiddenSheetsCore();

                _workBookPart.DeletePart(part);
                foreach (string alias in removedTableAliases) RemoveReservedTableName(alias);
                CompleteOwnedChartDataSheetRemoval(sheet.Name?.Value ?? sheetName);
                RemoveUnusedAuthoredQueryConnections(queryConnectionIds);
                wb.Save();
                MarkSheetCacheDirty();
                MarkRequiresSavePreflight();
            });
        }
    }
}
