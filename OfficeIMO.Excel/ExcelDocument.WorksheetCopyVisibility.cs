using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Column definitions the library created with the worksheet default width. Only these follow a later
        /// default-width change or count as empty when cleared; a loaded width that merely equals the default stays as
        /// authored. The table holds no strong references, so removed definitions are released with the DOM.
        /// </summary>
        internal System.Runtime.CompilerServices.ConditionalWeakTable<object, AssignedColumnWidth> DefaultWidthColumns { get; } = new();

        /// <summary>The width the library last assigned to a column it created.</summary>
        internal sealed class AssignedColumnWidth {
            internal AssignedColumnWidth(double width) => Width = width;
            internal double Width { get; set; }
        }

        /// <summary>
        /// Records the library-created default-width columns of every loaded worksheet by part and position, so a
        /// rollback that rebuilds the worksheet DOM can register the restored columns again.
        /// </summary>
        internal Dictionary<Uri, List<(int Position, uint? Min, uint? Max, double Width)>> CaptureDefaultWidthColumns() {
            var state = new Dictionary<Uri, List<(int Position, uint? Min, uint? Max, double Width)>>();
            foreach (WorksheetPart part in WorkbookPartRoot.WorksheetParts) {
                if (!part.IsRootElementLoaded) continue;
                List<Column>? columns = part.Worksheet?.GetFirstChild<Columns>()?.Elements<Column>().ToList();
                if (columns == null) continue;
                for (int position = 0; position < columns.Count; position++) {
                    if (!DefaultWidthColumns.TryGetValue(columns[position], out AssignedColumnWidth? assigned)) continue;
                    if (!state.TryGetValue(part.Uri, out var entries)) state[part.Uri] = entries = new();
                    entries.Add((position, columns[position].Min?.Value, columns[position].Max?.Value, assigned.Width));
                }
            }

            return state;
        }

        /// <summary>Registers the restored columns recorded by <see cref="CaptureDefaultWidthColumns"/>.</summary>
        internal void RestoreDefaultWidthColumns(Dictionary<Uri, List<(int Position, uint? Min, uint? Max, double Width)>> state) {
            if (state.Count == 0) return;
            foreach (WorksheetPart part in WorkbookPartRoot.WorksheetParts) {
                if (!state.TryGetValue(part.Uri, out var entries)) continue;
                List<Column>? columns = part.Worksheet?.GetFirstChild<Columns>()?.Elements<Column>().ToList();
                if (columns == null) continue;
                foreach (var entry in entries) {
                    if (entry.Position >= columns.Count) continue;
                    Column column = columns[entry.Position];
                    if (column.Min?.Value != entry.Min || column.Max?.Value != entry.Max || DefaultWidthColumns.TryGetValue(column, out _)) continue;
                    DefaultWidthColumns.Add(column, new AssignedColumnWidth(entry.Width));
                }
            }
        }

        /// <summary>
        /// Registers the copies of library-created default-width columns after a worksheet is cloned, so the copy keeps
        /// following the default width. Columns are paired by position and range; a mismatch registers nothing.
        /// </summary>
        internal void CarryDefaultWidthColumns(ExcelDocument source, Worksheet? sourceWorksheet, Worksheet? copiedWorksheet) {
            List<Column>? sourceColumns = sourceWorksheet?.GetFirstChild<Columns>()?.Elements<Column>().ToList();
            List<Column>? copiedColumns = copiedWorksheet?.GetFirstChild<Columns>()?.Elements<Column>().ToList();
            if (sourceColumns == null || copiedColumns == null || sourceColumns.Count != copiedColumns.Count) return;
            for (int index = 0; index < sourceColumns.Count; index++) {
                Column original = sourceColumns[index], copy = copiedColumns[index];
                if (source.DefaultWidthColumns.TryGetValue(original, out AssignedColumnWidth? assigned)
                    && original.Min?.Value == copy.Min?.Value && original.Max?.Value == copy.Max?.Value
                    && !DefaultWidthColumns.TryGetValue(copy, out _)) {
                    DefaultWidthColumns.Add(copy, new AssignedColumnWidth(assigned.Width));
                }
            }
        }

        /// <summary>
        /// Gives a copied worksheet the hidden or very hidden state of its source. The state lives on the workbook's
        /// <c>sheet</c> entry, not in the worksheet part, so a copy of the part alone is always visible.
        /// </summary>
        private static void CopyWorksheetVisibility(Sheet sourceSheet, Sheet copiedSheet) {
            copiedSheet.State = IsHiddenSheet(sourceSheet) ? sourceSheet.State!.Value : (SheetStateValues?)null;
        }

        /// <summary>
        /// Keeps a workbook openable after copies that kept their source's hidden state. A workbook needs a visible
        /// sheet and a visible active sheet, so when no sheet is visible the first copied worksheet is shown, and when
        /// the active sheet is hidden the first visible worksheet becomes active.
        /// </summary>
        private void EnsureVisibleActiveWorksheetAfterCopy(ExcelSheet firstCopiedSheet) {
            ExcelSheet? activate = null;
            EditWorkbookMarkup(workbook => {
                List<OfficeXmlNode> tabs = GetWorkbookTabs(workbook);
                bool changed = false;
                if (tabs.All(IsHiddenTab) && GetActiveWorksheetRelationshipId(firstCopiedSheet) is { } copiedId) {
                    OfficeXmlNode firstCopy = tabs.Find(tab => tab.Attribute(OfficeXmlNamespaces.Relationships, "id") == copiedId);
                    if (firstCopy.Exists) {
                        firstCopy.SetAttribute("state", null);
                        changed = true;
                    }
                }

                int? activeTab = GetActiveWorksheetIndex(workbook, tabs.Count);
                if (!activeTab.HasValue || !IsHiddenTab(tabs[activeTab.Value])) return changed;

                IReadOnlyList<ExcelSheet> worksheets = GetSheetsForLockedOperation();
                foreach (OfficeXmlNode tab in tabs) {
                    if (IsHiddenTab(tab)) continue;
                    string? relationshipId = tab.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    if (relationshipId == null) continue;
                    activate = worksheets.FirstOrDefault(sheet => GetActiveWorksheetRelationshipId(sheet) == relationshipId);
                    if (activate != null) return changed;
                }

                // Only a chart sheet is visible. Keep the copied worksheets hidden and show that sheet.
                int visibleTab = tabs.FindIndex(tab => !IsHiddenTab(tab));
                if (visibleTab < 0) return changed;
                OfficeXmlNode view = GetOrCreatePrimaryWorkbookViewForActiveWorksheet(workbook);
                view.SetUInt32Attribute("activeTab", (uint)visibleTab);
                view.SetUInt32Attribute("firstSheet", (uint)visibleTab);
                return true;
            }, preserveCalculationChain: true);

            if (activate != null) SetActiveWorksheet(activate);
        }

        /// <summary>
        /// Moves views of hidden tabs to the next visible tab or the previous one if needed.
        /// With no hidden tab specified, applies to every view on a hidden tab. The caller holds the document write lock.
        /// </summary>
        internal bool MoveActiveTabsOffHiddenSheetsCore(int? hiddenTab = null) {
            if (IsSdkDeferred) {
                return TryEditOwnedPackage((package, workbookPartName) =>
                    MoveActiveTabsOffHiddenSheets(ReadPartRoot(package, workbookPartName), hiddenTab, (id, viewIndex, selected) => {
                        string? target = package.GetRelationshipTarget(workbookPartName, id);
                        if (target != null && package.PartExists(target))
                            SetTabSelected(ReadPartRoot(package, target), viewIndex, selected);
                    }), preserveCalculationChain: true);
            }

            ExcelPartRef part = ExcelPartRef.Workbook(this);
            if (!MoveActiveTabsOffHiddenSheets(part.Root, hiddenTab, (id, viewIndex, selected) => {
                ExcelPartRef sheet = part.GetPartById(id);
                if ((sheet.Kind is ExcelPartKind.Worksheet or ExcelPartKind.Chartsheet) && SetTabSelected(sheet.Root, viewIndex, selected))
                    sheet.SaveRoot();
            })) return false;

            part.SaveRoot();
            MarkPackageDirty();
            return true;
        }

        private static bool MoveActiveTabsOffHiddenSheets(OfficeXmlNode workbook, int? hiddenTab, Action<string, uint, bool> setTab) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            List<OfficeXmlNode> tabs = GetWorkbookTabs(workbook);
            if (tabs.Count == 0) return false;

            bool ShouldMove(int index) => IsHiddenTab(tabs[index]) && (hiddenTab == null || hiddenTab == index);

            List<OfficeXmlNode> views = workbook.Child(ns, "bookViews").Children(ns, "workbookView").ToList();
            if (views.Count == 0) {
                if (!ShouldMove(0) || FindVisibleTab(tabs, 0) < 0) return false;
                views.Add(GetOrCreatePrimaryWorkbookViewForActiveWorksheet(workbook));
            }

            bool changed = false;
            for (int viewIndex = 0; viewIndex < views.Count; viewIndex++) {
                OfficeXmlNode view = views[viewIndex];
                int active = (int)Math.Min(view.UInt32Attribute("activeTab") ?? 0U, (uint)(tabs.Count - 1));
                if (!ShouldMove(active)) continue;
                int replacement = FindVisibleTab(tabs, active);
                if (replacement < 0) continue;
                view.SetUInt32Attribute("activeTab", (uint)replacement);
                if ((view.UInt32Attribute("firstSheet") ?? 0U) > (uint)replacement)
                    view.SetUInt32Attribute("firstSheet", (uint)replacement);
                if (tabs[active].Attribute(OfficeXmlNamespaces.Relationships, "id") is { } former)
                    setTab(former, (uint)viewIndex, false);
                if (tabs[replacement].Attribute(OfficeXmlNamespaces.Relationships, "id") is { } next)
                    setTab(next, (uint)viewIndex, true);
                changed = true;
            }
            return changed;
        }

        /// <summary>Updates a matching window on a worksheet or chart sheet. Only a worksheet can acquire a new primary view.</summary>
        private static bool SetTabSelected(OfficeXmlNode sheet, uint viewIndex, bool selected) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            bool isWorksheet = sheet.Is(ns, "worksheet");
            if (!isWorksheet && !sheet.Is(ns, "chartsheet")) return false;

            OfficeXmlNode views = sheet.Child(ns, "sheetViews");
            OfficeXmlNode view = default;
            foreach (OfficeXmlNode candidate in views.Children(ns, "sheetView")) {
                if ((candidate.UInt32Attribute("workbookViewId") ?? 0U) == viewIndex) {
                    view = candidate;
                    break;
                }
            }
            if (view.IsNone) {
                if (!selected || viewIndex != 0U || !isWorksheet) return false;
                if (views.Exists) {
                    view = views.InsertBefore(views.CreateElement(ns, "sheetView"), views.Child(ns, "extLst"));
                } else {
                    view = GetOrCreatePrimarySheetViewForActiveWorksheet(sheet);
                }
                view.SetUInt32Attribute("workbookViewId", viewIndex);
            }

            if (selected) view.SetBooleanAttribute("tabSelected", true);
            else if (view.BooleanAttribute("tabSelected") == true) view.SetAttribute("tabSelected", null);
            return true;
        }

        /// <summary>
        /// Applies an imported workbook view's active and first tab. Values at the implicit first tab are not
        /// written, so a workbook whose view is the default keeps no workbook view.
        /// </summary>
        internal void ApplyImportedActiveTab(uint? activeTab, uint? firstSheet, int sourceTabCount) {
            Locking.ExecuteWrite(EnsureLock(), () => {
                int count = WorkbookRoot.Sheets?.Elements<Sheet>().Count() ?? 0;
                // Source indexes only name the same tabs when every source tab was projected, in order.
                if (count == 0 || count != sourceTabCount) return;
                uint active = Math.Min(activeTab ?? 0U, (uint)(count - 1));
                uint first = Math.Min(firstSheet ?? 0U, (uint)(count - 1));
                if (active == 0U && first == 0U) return;
                WorkbookView view = (WorkbookView)GetOrCreatePrimaryWorkbookViewForActiveWorksheet(OfficeXmlNode.FromSdk(WorkbookRoot)).SdkElement!;
                view.ActiveTab = active;
                if (first != 0U) view.FirstSheet = first;
                WorkbookRoot.Save();
            });
        }

        /// <summary>Used after imports whose source workbook view is not carried over.</summary>
        internal void EnsureActiveTabVisible() =>
            Locking.ExecuteWrite(EnsureLock(), () => { MoveActiveTabsOffHiddenSheetsCore(); });

        private static bool IsHiddenTab(OfficeXmlNode tab) => tab.Attribute("state") is "hidden" or "veryHidden";

        private static int FindVisibleTab(IReadOnlyList<OfficeXmlNode> tabs, int hiddenTab) {
            for (int index = hiddenTab + 1; index < tabs.Count; index++) {
                if (!IsHiddenTab(tabs[index])) return index;
            }
            for (int index = hiddenTab - 1; index >= 0; index--) {
                if (!IsHiddenTab(tabs[index])) return index;
            }
            return -1;
        }
    }
}
