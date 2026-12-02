using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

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
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetParts(this)) {
                if (!part.IsRootLoaded) continue;
                Uri uri = part.Uri;
                List<OfficeXmlNode> columns = GetWorksheetColumns(part.Root);
                for (int position = 0; position < columns.Count; position++) {
                    OfficeXmlNode column = columns[position];
                    if (column.SdkElement is not { } identity || !DefaultWidthColumns.TryGetValue(identity, out AssignedColumnWidth? assigned)) continue;
                    if (!state.TryGetValue(uri, out var entries)) state[uri] = entries = new();
                    entries.Add((position, column.UInt32Attribute("min"), column.UInt32Attribute("max"), assigned.Width));
                }
            }

            return state;
        }

        /// <summary>Registers the restored columns recorded by <see cref="CaptureDefaultWidthColumns"/>.</summary>
        internal void RestoreDefaultWidthColumns(Dictionary<Uri, List<(int Position, uint? Min, uint? Max, double Width)>> state) {
            if (state.Count == 0) return;
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetParts(this)) {
                if (!state.TryGetValue(part.Uri, out var entries)) continue;
                List<OfficeXmlNode> columns = GetWorksheetColumns(part.Root);
                foreach (var entry in entries) {
                    if (entry.Position >= columns.Count) continue;
                    OfficeXmlNode column = columns[entry.Position];
                    if (column.SdkElement is not { } identity || column.UInt32Attribute("min") != entry.Min
                        || column.UInt32Attribute("max") != entry.Max || DefaultWidthColumns.TryGetValue(identity, out _)) continue;
                    DefaultWidthColumns.Add(identity, new AssignedColumnWidth(entry.Width));
                }
            }
        }

        /// <summary>
        /// Registers the copies of library-created default-width columns after a worksheet is cloned, so the copy keeps
        /// following the default width. Columns are paired by position and range; a mismatch registers nothing.
        /// </summary>
        internal void CarryDefaultWidthColumns(ExcelDocument source, object? sourceWorksheet, object? copiedWorksheet) =>
            CarryDefaultWidthColumns(source, OfficeXmlNode.FromSdk(sourceWorksheet), OfficeXmlNode.FromSdk(copiedWorksheet));

        internal void CarryDefaultWidthColumns(ExcelDocument source, OfficeXmlNode sourceWorksheet, OfficeXmlNode copiedWorksheet) {
            List<OfficeXmlNode> sourceColumns = GetWorksheetColumns(sourceWorksheet);
            List<OfficeXmlNode> copiedColumns = GetWorksheetColumns(copiedWorksheet);
            if (sourceColumns.Count != copiedColumns.Count) return;
            for (int index = 0; index < sourceColumns.Count; index++) {
                OfficeXmlNode original = sourceColumns[index], copy = copiedColumns[index];
                if (original.SdkElement is { } originalIdentity && copy.SdkElement is { } copyIdentity
                    && source.DefaultWidthColumns.TryGetValue(originalIdentity, out AssignedColumnWidth? assigned)
                    && original.UInt32Attribute("min") == copy.UInt32Attribute("min")
                    && original.UInt32Attribute("max") == copy.UInt32Attribute("max")
                    && !DefaultWidthColumns.TryGetValue(copyIdentity, out _)) {
                    DefaultWidthColumns.Add(copyIdentity, new AssignedColumnWidth(assigned.Width));
                }
            }
        }

        private static List<OfficeXmlNode> GetWorksheetColumns(OfficeXmlNode worksheet) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            return worksheet.Child(spreadsheet, "cols").Children(spreadsheet, "col").ToList();
        }

        /// <summary>
        /// Gives a copied worksheet the hidden or very hidden state of its source. The state lives on the workbook's
        /// <c>sheet</c> entry, not in the worksheet part, so a copy of the part alone is always visible.
        /// </summary>
        private static void CopyWorksheetVisibility(object sourceSheet, object copiedSheet) {
            OfficeXmlNode source = OfficeXmlNode.FromSdk(sourceSheet);
            OfficeXmlNode.FromSdk(copiedSheet).SetAttribute("state", IsHiddenTab(source) ? source.Attribute("state") : null);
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

        internal bool TryReadOwnedSheetVisibility(ExcelDeferredSheet? entry, out string? state) {
            if (entry == null) {
                state = null;
                return false;
            }
            return TryReadOwnedPackage((package, workbook) => {
                if (!workbook.Sheets.Contains(entry))
                    throw new InvalidOperationException("The worksheet is no longer part of the workbook.");
                return FindOwnedSheetEntry(ReadPartRoot(package, workbook.WorkbookPartName), entry).Attribute("state");
            }, out state);
        }

        internal bool TrySetOwnedSheetVisibility(ExcelDeferredSheet? entry, string? state, bool moveActiveTab) {
            if (entry == null) return false;
            return Locking.ExecuteWrite(EnsureLock(), () => {
                if (_deferredWorkbook is not { } workbook || _deferredReadOnly || _directDataSetSaveCandidate != null) return false;
                if (!workbook.Sheets.Contains(entry))
                    throw new InvalidOperationException("The worksheet is no longer part of the workbook.");
                TryEditOwnedPackage((package, partName) => {
                    OfficeXmlNode root = ReadPartRoot(package, partName);
                    OfficeXmlNode tab = FindOwnedSheetEntry(root, entry);
                    bool stateChanged = tab.Attribute("state") != state;
                    if (stateChanged) tab.SetAttribute("state", state);
                    bool viewChanged = moveActiveTab && MoveOwnedActiveTabsOffHiddenSheets(package, partName, root, GetTabIndex(root, tab));
                    return stateChanged || viewChanged;
                }, preserveCalculationChain: true);
                return true;
            });
        }

        private static OfficeXmlNode FindOwnedSheetEntry(OfficeXmlNode workbook, ExcelDeferredSheet entry) {
            OfficeXmlNode tab = GetWorkbookTabs(workbook).Find(item =>
                item.Attribute(OfficeXmlNamespaces.Relationships, "id") == entry.RelationshipId
                && item.UInt32Attribute("sheetId") == entry.SheetId);
            if (tab.IsNone) throw new InvalidOperationException("The worksheet is no longer part of the workbook.");
            return tab;
        }

        internal static int GetTabIndex(OfficeXmlNode workbook, OfficeXmlNode entry) =>
            GetWorkbookTabs(workbook).FindIndex(tab => tab == entry);

        private static bool MoveOwnedActiveTabsOffHiddenSheets(OfficeOpcEditablePackage package, string workbookPartName,
            OfficeXmlNode workbook, int? hiddenTab) =>
            MoveActiveTabsOffHiddenSheets(workbook, hiddenTab, (id, viewIndex, selected) => {
                string? target = package.GetRelationshipTarget(workbookPartName, id);
                if (target != null && package.PartExists(target))
                    SetTabSelected(ReadPartRoot(package, target), viewIndex, selected);
            });

        /// <summary>
        /// Moves views of hidden tabs to the next visible tab or the previous one if needed.
        /// With no hidden tab specified, applies to every view on a hidden tab. The caller holds the document write lock.
        /// </summary>
        internal bool MoveActiveTabsOffHiddenSheetsCore(int? hiddenTab = null) {
            if (IsSdkDeferred) {
                return TryEditOwnedPackage((package, workbookPartName) =>
                    MoveOwnedActiveTabsOffHiddenSheets(package, workbookPartName, ReadPartRoot(package, workbookPartName), hiddenTab),
                    preserveCalculationChain: true);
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
            EditWorkbookMarkup(workbook => {
                int count = GetWorkbookTabs(workbook).Count;
                // Source indexes only name the same tabs when every source tab was projected, in order.
                if (count == 0 || count != sourceTabCount) return false;
                uint active = Math.Min(activeTab ?? 0U, (uint)(count - 1));
                uint first = Math.Min(firstSheet ?? 0U, (uint)(count - 1));
                if (active == 0U && first == 0U) return false;
                OfficeXmlNode view = GetOrCreatePrimaryWorkbookViewForActiveWorksheet(workbook);
                view.SetUInt32Attribute("activeTab", active);
                if (first != 0U) view.SetUInt32Attribute("firstSheet", first);
                return true;
            }, preserveCalculationChain: true);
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
