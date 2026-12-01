using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static readonly ConditionalWeakTable<ExcelDeferredSheet, Dictionary<(bool Row, uint Index), ExcelPageBreak.Attachment>>
            DeferredPageBreaks = new();
        private List<(bool Row, WeakReference<ExcelPageBreak.Attachment> Attachment)>? _pageBreakHandles;

        internal readonly record struct PageBreakHandlePosition(ExcelPageBreak.Attachment Attachment, bool Row, uint Index);

        /// <summary>Adds a manual worksheet row page break after the specified one-based row.</summary>
        public ExcelPageBreak AddManualRowPageBreak(int row, bool save = true) {
            ValidatePageBreakIndex(row, ExcelA1.MaxRows, nameof(row));
            return AddManualPageBreak((uint)row, isRowBreak: true, save);
        }

        /// <summary>Adds a manual worksheet column page break after the specified one-based column.</summary>
        public ExcelPageBreak AddManualColumnPageBreak(int column, bool save = true) {
            ValidatePageBreakIndex(column, ExcelA1.MaxColumns, nameof(column));
            return AddManualPageBreak((uint)column, isRowBreak: false, save);
        }

        /// <summary>Gets one-based worksheet rows that have a manual page break after them.</summary>
        public IReadOnlyList<int> GetManualRowPageBreaks() =>
            ReadPageBreaks(isRowBreak: true);

        /// <summary>Gets one-based worksheet columns that have a manual page break after them.</summary>
        public IReadOnlyList<int> GetManualColumnPageBreaks() =>
            ReadPageBreaks(isRowBreak: false);

        /// <summary>Removes a manual worksheet row page break.</summary>
        public bool RemoveManualRowPageBreak(int row, bool save = true) {
            ValidatePageBreakIndex(row, ExcelA1.MaxRows, nameof(row));
            return RemoveManualPageBreak((uint)row, isRowBreak: true, save);
        }

        /// <summary>Removes a manual worksheet column page break.</summary>
        public bool RemoveManualColumnPageBreak(int column, bool save = true) {
            ValidatePageBreakIndex(column, ExcelA1.MaxColumns, nameof(column));
            return RemoveManualPageBreak((uint)column, isRowBreak: false, save);
        }

        /// <summary>Clears all manual worksheet row page breaks.</summary>
        public bool ClearManualRowPageBreaks(bool save = true) =>
            ClearManualPageBreaks(rows: true, columns: false, save);

        /// <summary>Clears all manual worksheet column page breaks.</summary>
        public bool ClearManualColumnPageBreaks(bool save = true) =>
            ClearManualPageBreaks(rows: false, columns: true, save);

        /// <summary>Clears all manual worksheet row and column page breaks.</summary>
        public bool ClearManualPageBreaks(bool save = true) =>
            ClearManualPageBreaks(rows: true, columns: true, save);

        private IReadOnlyList<int> ReadPageBreaks(bool isRowBreak) =>
            _excelDocument.ExecuteReadWithoutMaterializing(() =>
                _excelDocument.TryReadOwnedWorksheet(DeferredEntry, worksheet => GetManualPageBreaks(worksheet, isRowBreak),
                    out IReadOnlyList<int> owned) ? owned : GetManualPageBreaks(ViewWorksheetRoot, isRowBreak));

        private ExcelPageBreak AddManualPageBreak(uint index, bool isRowBreak, bool save) =>
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                OfficeXmlNode element = default;
                ExcelDeferredSheet? owner = EditPageBreaks(worksheet => {
                    OfficeXmlNode breaks = GetOrCreatePageBreaks(worksheet, isRowBreak);
                    element = FindPageBreak(breaks, index, manualOnly: false);
                    if (element.IsNone) {
                        element = breaks.Append(breaks.CreateElement(WorksheetMarkup, "brk"));
                        element.SetUInt32Attribute("id", index);
                    }
                    element.SetUInt32Attribute("min", 0U);
                    element.SetUInt32Attribute("max", (uint)(isRowBreak ? ExcelA1.MaxColumns - 1 : ExcelA1.MaxRows - 1));
                    element.SetBooleanAttribute("man", true);
                    UpdatePageBreakCounts(breaks);
                    return true;
                }, save);
                if (owner == null) return RetainPageBreak(new ExcelPageBreak.Attachment(index, element), isRowBreak);

                var handles = DeferredPageBreaks.GetValue(owner, static _ => new());
                var key = (isRowBreak, index);
                if (!handles.TryGetValue(key, out ExcelPageBreak.Attachment? attachment)) {
                    attachment = new ExcelPageBreak.Attachment(index);
                    handles.Add(key, attachment);
                }
                return RetainPageBreak(attachment, isRowBreak);
            });

        private ExcelPageBreak RetainPageBreak(ExcelPageBreak.Attachment attachment, bool isRowBreak) {
            (_pageBreakHandles ??= new()).Add((isRowBreak, new WeakReference<ExcelPageBreak.Attachment>(attachment)));
            return new ExcelPageBreak(this, attachment, isRowBreak);
        }

        internal IReadOnlyList<PageBreakHandlePosition> CapturePageBreakHandlePositions() {
            if (_pageBreakHandles == null) return Array.Empty<PageBreakHandlePosition>();
            OfficeXmlNode worksheet = ViewWorksheetRoot;
            BindMaterializedPageBreakHandles(worksheet);
            var positions = new List<PageBreakHandlePosition>();
            for (int index = _pageBreakHandles.Count - 1; index >= 0; index--) {
                var (row, reference) = _pageBreakHandles[index];
                if (!reference.TryGetTarget(out ExcelPageBreak.Attachment? attachment)) {
                    _pageBreakHandles.RemoveAt(index);
                    continue;
                }
                OfficeXmlNode collection = worksheet.Child(WorksheetMarkup, PageBreakCollectionName(row));
                OfficeXmlNode node = attachment.MaterializedNode;
                if (collection.Exists && node.Exists && node.Parent == collection && node.UInt32Attribute("id") is uint id)
                    positions.Add(new PageBreakHandlePosition(attachment, row, id));
            }
            return positions;
        }

        internal void RestorePageBreakHandlePositions(IReadOnlyList<PageBreakHandlePosition> positions) {
            OfficeXmlNode worksheet = ViewWorksheetRoot;
            foreach (var (attachment, row, index) in positions) {
                OfficeXmlNode collection = worksheet.Child(WorksheetMarkup, PageBreakCollectionName(row));
                attachment.MaterializedNode = FindPageBreak(collection, index, manualOnly: false);
            }
        }

        internal int ReadPageBreakIndex(ExcelPageBreak.Attachment attachment, bool isRowBreak) {
            // A previously deferred sheet can bind under a shared document read lock. Use its original
            // entry so the package gate also covers the transition to the part-backed attachment.
            if (_excelDocument.TryReadOwnedWorksheet(_deferredEntry, worksheet =>
                RequirePageBreak(worksheet, attachment, isRowBreak).UInt32Attribute("id")!.Value, out uint index))
                return checked((int)index);
            OfficeXmlNode materialized = ViewWorksheetRoot;
            BindMaterializedPageBreakHandles(materialized);
            return checked((int)RequirePageBreak(materialized, attachment, isRowBreak).UInt32Attribute("id")!.Value);
        }

        private OfficeXmlNode RequirePageBreak(OfficeXmlNode worksheet, ExcelPageBreak.Attachment attachment, bool isRowBreak) {
            OfficeXmlNode collection = worksheet.Child(WorksheetMarkup, PageBreakCollectionName(isRowBreak));
            if (attachment.MaterializedNode is { Exists: true } node) {
                if (node.Parent == collection && collection.Exists && ExcelPartRef.IsSheetAttached(this)) return node;
            } else if (DeferredEntry is { } entry && DeferredPageBreaks.TryGetValue(entry, out var handles)
                && handles.TryGetValue((isRowBreak, attachment.Index), out var current) && ReferenceEquals(current, attachment)) {
                OfficeXmlNode ownedNode = FindPageBreak(collection, attachment.Index, manualOnly: false);
                if (ownedNode.Exists) return ownedNode;
            }
            throw new InvalidOperationException("The page break has been removed or replaced.");
        }

        internal void RemovePageBreak(ExcelPageBreak.Attachment attachment, bool isRowBreak, bool save) =>
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                bool removed = false;
                ExcelDeferredSheet? owner = EditPageBreaks(worksheet => {
                    OfficeXmlNode element = RequirePageBreak(worksheet, attachment, isRowBreak);
                    removed = element.BooleanAttribute("man") == true;
                    if (removed) RemovePageBreakNode(element);
                    return true;
                }, save);
                if (removed && owner != null && DeferredPageBreaks.TryGetValue(owner, out var handles))
                    handles.Remove((isRowBreak, attachment.Index));
            });

        private bool RemoveManualPageBreak(uint index, bool isRowBreak, bool save) =>
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                bool changed = false;
                ExcelDeferredSheet? owner = EditPageBreaks(worksheet => {
                    OfficeXmlNode breaks = worksheet.Child(WorksheetMarkup, PageBreakCollectionName(isRowBreak));
                    OfficeXmlNode element = FindPageBreak(breaks, index, manualOnly: true);
                    if (element.IsNone) return false;
                    RemovePageBreakNode(element);
                    changed = true;
                    return true;
                }, save);
                if (changed && owner != null && DeferredPageBreaks.TryGetValue(owner, out var handles))
                    handles.Remove((isRowBreak, index));
                return changed;
            });

        private bool ClearManualPageBreaks(bool rows, bool columns, bool save) =>
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                bool changed = false;
                ExcelDeferredSheet? owner = EditPageBreaks(worksheet => {
                    if (rows) changed = ClearManualPageBreaks(worksheet.Child(WorksheetMarkup, "rowBreaks"));
                    if (columns) changed |= ClearManualPageBreaks(worksheet.Child(WorksheetMarkup, "colBreaks"));
                    return changed;
                }, save);
                if (changed && owner != null && DeferredPageBreaks.TryGetValue(owner, out var handles)) {
                    foreach (var key in handles.Keys.Where(key => key.Row ? rows : columns).ToArray())
                        handles.Remove(key);
                }
                return changed;
            });

        private ExcelDeferredSheet? EditPageBreaks(Func<OfficeXmlNode, bool> edit, bool save) {
            if (DeferredEntry is { } entry && _excelDocument.FileOpenAccess != FileAccess.Read
                && _excelDocument.TryEditPageBreakMarkup(entry, edit)) return entry;

            if (_excelDocument.HasDeferredDirectDataSetImport) _excelDocument.MaterializeDeferredDataSetImport();
            OfficeXmlNode worksheet = ViewWorksheetRoot;
            BindMaterializedPageBreakHandles(worksheet);
            if (edit(worksheet)) {
                MarkRequiresSavePreparation();
                if (save) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            }
            return null;
        }

        // Resolve existing handles when the live worksheet markup is first needed by a page-break operation.
        private void BindMaterializedPageBreakHandles(OfficeXmlNode worksheet) {
            ExcelDeferredSheet? entry = _deferredEntry;
            if (entry == null || !DeferredPageBreaks.TryGetValue(entry, out var handles)) return;
            foreach (var pair in handles) {
                OfficeXmlNode collection = worksheet.Child(WorksheetMarkup, PageBreakCollectionName(pair.Key.Row));
                pair.Value.MaterializedNode = FindPageBreak(collection, pair.Key.Index, manualOnly: false);
            }
            DeferredPageBreaks.Remove(entry);
        }

        private static void RemovePageBreakNode(OfficeXmlNode element) {
            OfficeXmlNode breaks = element.Parent;
            element.Remove();
            UpdatePageBreakCounts(breaks);
        }

        private static bool ClearManualPageBreaks(OfficeXmlNode breaks) {
            bool changed = false;
            foreach (OfficeXmlNode element in breaks.Children(WorksheetMarkup, "brk").ToList()) {
                if (element.BooleanAttribute("man") != true) continue;
                element.Remove();
                changed = true;
            }
            if (changed) UpdatePageBreakCounts(breaks);
            return changed;
        }

        private static OfficeXmlNode FindPageBreak(OfficeXmlNode breaks, uint index, bool manualOnly) {
            foreach (OfficeXmlNode element in breaks.Children(WorksheetMarkup, "brk")) {
                if (element.UInt32Attribute("id") == index && (!manualOnly || element.BooleanAttribute("man") == true))
                    return element;
            }
            return default;
        }

        private static IReadOnlyList<int> GetManualPageBreaks(OfficeXmlNode worksheet, bool isRowBreak) {
            int maximum = isRowBreak ? ExcelA1.MaxRows : ExcelA1.MaxColumns;
            var indexes = new SortedSet<int>();
            foreach (OfficeXmlNode element in worksheet.Child(WorksheetMarkup, PageBreakCollectionName(isRowBreak))
                .Children(WorksheetMarkup, "brk")) {
                if (element.BooleanAttribute("man") == true && element.UInt32Attribute("id") is uint index
                    && index > 0U && index <= maximum) {
                    indexes.Add((int)index);
                }
            }
            return indexes.ToArray();
        }

        private static OfficeXmlNode GetOrCreatePageBreaks(OfficeXmlNode worksheet, bool isRowBreak) {
            string name = PageBreakCollectionName(isRowBreak);
            OfficeXmlNode breaks = worksheet.Child(WorksheetMarkup, name);
            if (breaks.Exists) return breaks;
            return InsertWorksheetElement(worksheet, name);
        }

        private static void UpdatePageBreakCounts(OfficeXmlNode breaks) {
            uint count = 0;
            uint manualCount = 0;
            foreach (OfficeXmlNode element in breaks.Children(WorksheetMarkup, "brk")) {
                count++;
                if (element.BooleanAttribute("man") == true) manualCount++;
            }
            if (count == 0) {
                breaks.Remove();
                return;
            }
            breaks.SetUInt32Attribute("count", count);
            breaks.SetUInt32Attribute("manualBreakCount", manualCount);
        }

        private static IEnumerable<OfficeXmlNode> StructuralPageBreakCollections(OfficeXmlNode worksheet, bool isRowBreak) {
            string collectionName = PageBreakCollectionName(isRowBreak);
            foreach (OfficeXmlNode child in ReadCompatibleMetadataChildren(worksheet, allChoices: true)) {
                if (child.Is(WorksheetMarkup, collectionName)) {
                    yield return child;
                } else if (child.Is(WorksheetMarkup, "customSheetViews")) {
                    foreach (OfficeXmlNode view in ReadCompatibleMetadataChildren(child, allChoices: true)) {
                        if (!view.Is(WorksheetMarkup, "customSheetView")) continue;
                        foreach (OfficeXmlNode setting in ReadCompatibleMetadataChildren(view, allChoices: true)) {
                            if (setting.Is(WorksheetMarkup, collectionName)) yield return setting;
                        }
                    }
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> StructuralPageBreakNodes(OfficeXmlNode worksheet, bool isRowBreak) {
            foreach (OfficeXmlNode collection in StructuralPageBreakCollections(worksheet, isRowBreak))
                foreach (OfficeXmlNode pageBreak in collection.Children(WorksheetMarkup, "brk")) yield return pageBreak;
        }

        private void RemapStructuralPageBreaks(OfficeXmlNode worksheet, bool isRowBreak, int firstAffected,
            int delta, int? lastDeleted) {
            BindMaterializedPageBreakHandles(worksheet);
            int maximum = isRowBreak ? ExcelA1.MaxRows : ExcelA1.MaxColumns;
            foreach (OfficeXmlNode collection in StructuralPageBreakCollections(worksheet, isRowBreak).ToList()) {
                bool changed = false;
                foreach (OfficeXmlNode pageBreak in collection.Children(WorksheetMarkup, "brk").ToList()) {
                    // Preserve imported out-of-grid identifiers without narrowing the unsigned original value.
                    if (pageBreak.UInt32Attribute("id") is not uint index || index > maximum || index < firstAffected) continue;
                    int shifted = checked((int)index + delta);
                    if (lastDeleted is int last && index <= last || shifted < 1 || shifted > maximum) pageBreak.Remove();
                    else pageBreak.SetUInt32Attribute("id", (uint)shifted);
                    changed = true;
                }
                if (changed) UpdatePageBreakCounts(collection);
            }
        }

        private static string PageBreakCollectionName(bool isRowBreak) => isRowBreak ? "rowBreaks" : "colBreaks";

        private static void ValidatePageBreakIndex(int index, int maximum, string parameterName) {
            if (index <= 0 || index > maximum) {
                string kind = maximum == ExcelA1.MaxRows ? "Row" : "Column";
                throw new ArgumentOutOfRangeException(parameterName, $"{kind} page break must be between 1 and the Excel {kind.ToLowerInvariant()} limit.");
            }
        }
    }
    public partial class ExcelDocument {
        internal bool TryEditPageBreakMarkup(ExcelDeferredSheet entry, Func<OfficeXmlNode, bool> edit) {
            if (_deferredWorkbook is not { } workbook || _directDataSetSaveCandidate != null) return false;
            if (!workbook.Sheets.Contains(entry))
                throw new InvalidOperationException("The worksheet is no longer part of the workbook.");

            // This edit only touches worksheet metadata, so pending cell values can remain in their recorder.
            if (TryEditOwnedPackage((package, _) => edit(ReadPartRoot(package, entry.PartName)), preserveCalculationChain: true))
                entry.IsNewSheet = false;
            return true;
        }
    }
}
