using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Core.Internal;
using System.Xml;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        private const int SpreadsheetML = OfficeXmlNamespaces.SpreadsheetML;
        // The workbook's shared string part once a value has needed it.
        private ExcelPartRef _sharedStringPart;

        // The last shared string table read from an editable workbook, with the tree and edit count it was read at.
        private EditableSharedStrings? _editableSharedStrings;

        private sealed class EditableSharedStrings {
            internal EditableSharedStrings(ExcelPartRef workbook, OfficeXmlTree? tree, int version, SharedStringCache cache) {
                Workbook = workbook;
                Tree = tree;
                Version = version;
                Cache = cache;
            }

            internal ExcelPartRef Workbook { get; }
            internal OfficeXmlTree? Tree { get; }
            internal int Version { get; }
            internal SharedStringCache Cache { get; }
        }

        /// <summary>
        /// The shared strings of an editable workbook, reused while the table's tree has not been edited.
        /// Building the table reads every item, so building it per cell made reading a sheet quadratic.
        /// </summary>
        internal SharedStringCache EditableSharedStringSnapshot(ExcelPartRef workbook) {
            // Reading cell by cell asks for this per cell, so a part that is already known is not looked up again.
            ExcelPartRef known = _sharedStringPart;
            ExcelPartRef part = known.Exists ? known : workbook.FindWorkbookPart(ExcelReadWorkbookParts.SharedStrings);
            OfficeXmlTree? tree = part.IsNone ? null : part.Root.Tree;
            EditableSharedStrings? current = Volatile.Read(ref _editableSharedStrings);
            if (current != null && current.Tree == tree && current.Workbook == workbook && (tree == null || current.Version == tree.Version)) {
                return current.Cache;
            }

            // The version is read before the table: a string appended while it loads then leaves the snapshot stale.
            int version = tree?.Version ?? 0;
            SharedStringCache cache = SharedStringCache.Build(workbook, new ExcelReaderOptions());
            Volatile.Write(ref _editableSharedStrings, new EditableSharedStrings(workbook, tree, version, cache));
            return cache;
        }

        // The table's <si> items by index, with the table and edit count they were listed at.
        private SharedStringItems? _sharedStringItems;

        private sealed class SharedStringItems {
            internal SharedStringItems(OfficeXmlNode table, int version, List<OfficeXmlNode> items) {
                Table = table;
                Version = version;
                Items = items;
            }

            internal OfficeXmlNode Table { get; }
            internal int Version { get; }
            internal List<OfficeXmlNode> Items { get; }
        }

        /// <summary>
        /// The shared string item at an index of the table, or none. The items are listed once per edit of the table:
        /// walking them per cell made reading rich text, and so rendering a text-heavy sheet, quadratic.
        /// </summary>
        internal OfficeXmlNode SharedStringItemAt(OfficeXmlNode table, int index) {
            if (table.Tree is not { } tree || index < 0) return OfficeXmlNode.None;
            SharedStringItems? current = Volatile.Read(ref _sharedStringItems);
            if (current == null || current.Table != table || current.Version != tree.Version) {
                // The version is read before the items: a string appended while they are listed leaves the list stale.
                int version = tree.Version;
                current = new SharedStringItems(table, version, table.Children(SpreadsheetML, "si").ToList());
                Volatile.Write(ref _sharedStringItems, current);
            }

            List<OfficeXmlNode> items = current.Items;
            if (index < items.Count) return items[index];
            return OfficeXmlNode.None;
        }

        internal void ResetMutationCachesAfterRollback(IReadOnlyList<ExcelDrawingHandle.ReloadSnapshot>? drawingHandles) {
            _sharedStringPart = default;
            _editableSharedStrings = null;
            _sharedStringItems = null;
            _sharedStringCache.Clear();
            _sharedStringTableCount = -1;
            _sharedStringTableDirty = false;
            _tableNameCache = null;
            _nextTableId = null;
            // Rollback replaces Workbook/Worksheet DOM roots while retaining their package parts.
            // Every live alias must resolve the restored metadata and discard cached old DOM nodes.
            _cachedSheets = null;
            _sheetCacheDirty = true;
            RebindSheetWrappersAfterPackageReload(CaptureActiveSheetPartsForReload(), packageWasSaved: false);
            // Ordinary cache invalidation keeps drawing DOMs; rollback supplies their pre-mutation identities.
            if (drawingHandles != null) RebindDrawingHandlesAfterPackageReload(drawingHandles);
        }

        /// <summary>The workbook's shared string part, added with an empty table when the workbook has none.</summary>
        internal ExcelPartRef SharedStringPart {
            get {
                // Check if already initialized without lock first (double-check locking pattern)
                if (_sharedStringPart.Exists) {
                    return _sharedStringPart;
                }

                // Check if we're in a NoLock scope or already have a lock - if so, initialize without locking
                if (Locking.IsNoLock || (_lock != null && _lock.IsWriteLockHeld)) {
                    return FindOrAddSharedStringPart();
                }

                // Use write lock for initialization when no lock is held
                return Locking.ExecuteWrite(EnsureLock(), () => _sharedStringPart.Exists ? _sharedStringPart : FindOrAddSharedStringPart());
            }
        }

        private ExcelPartRef FindOrAddSharedStringPart() {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPartRef existing = workbook.FirstPartOfKind(ExcelPartKind.SharedStrings);
            if (existing.Exists) {
                _sharedStringPart = existing;
            } else {
                ExcelPartRef added = workbook.AddNewPart(ExcelPartKind.SharedStrings);
                added.EnsureSharedStringRoot();
                _sharedStringTableCount = 0;
                // Published last: SharedStringPart reads it without the lock, and must not meet a part without its table.
                _sharedStringPart = added;
            }
            return _sharedStringPart;
        }

        /// <summary>The shared string table root, created empty when the part has none.</summary>
        private OfficeXmlNode SharedStringRoot => SharedStringPart.EnsureSharedStringRoot();

        internal int GetSharedStringIndex(string text) {
            return GetSharedStringIndex(text, validateNewString: false);
        }

        private void SaveSharedStringsPreservingLineEndings() {
            if (_sharedStringPart.IsNone || _sharedStringPart.Root is not { Exists: true } table) return;
            const int itemMarkupLength = 24; // <si><t></t></si> and a few escaped characters
            long expectedLength = 256;
            foreach (string text in _sharedStringCache.Keys) expectedLength += text.Length + itemMarkupLength;
            _sharedStringPart.SavePartMarkup(table, expectedLength);
        }

        internal int GetSharedStringIndex(string text, bool validateNewString) {
            if (Locking.IsNoLock || (_lock != null && _lock.IsWriteLockHeld)) {
                return GetSharedStringIndexCore(text, validateNewString);
            }

            lock (_sharedStringLock) {
                return GetSharedStringIndexCore(text, validateNewString);
            }
        }

        internal int GetSharedStringIndex(string text, bool validateNewString, out bool containsLineBreak) {
            if (Locking.IsNoLock || (_lock != null && _lock.IsWriteLockHeld)) {
                return GetSharedStringIndexCore(text, validateNewString, out containsLineBreak);
            }

            lock (_sharedStringLock) {
                return GetSharedStringIndexCore(text, validateNewString, out containsLineBreak);
            }
        }

        internal bool TryGetExistingSharedStringIndex(string text, out int index, out bool containsLineBreak, out int sharedStringCount) {
            if (Locking.IsNoLock || (_lock != null && _lock.IsWriteLockHeld)) {
                return TryGetExistingSharedStringIndexCore(text, out index, out containsLineBreak, out sharedStringCount);
            }

            lock (_sharedStringLock) {
                return TryGetExistingSharedStringIndexCore(text, out index, out containsLineBreak, out sharedStringCount);
            }
        }

        internal bool TryGetOrAddSharedStringIndexBelowLimit(string text, int addLimit, bool validateNewString, out int index, out bool containsLineBreak) {
            if (Locking.IsNoLock || (_lock != null && _lock.IsWriteLockHeld)) {
                return TryGetOrAddSharedStringIndexBelowLimitCore(text, addLimit, validateNewString, out index, out containsLineBreak);
            }

            lock (_sharedStringLock) {
                return TryGetOrAddSharedStringIndexBelowLimitCore(text, addLimit, validateNewString, out index, out containsLineBreak);
            }
        }

        private int GetSharedStringIndexCore(string text, bool validateNewString) {
            // Check cache first
            if (_sharedStringCache.TryGetValue(text, out int cachedIndex)) {
                return cachedIndex;
            }

            OfficeXmlNode sharedStringTable = SharedStringRoot;
            int tableCount = EnsureSharedStringCacheAndCount(sharedStringTable);

            // Check again after rebuilding cache
            if (_sharedStringCache.TryGetValue(text, out int foundIndex)) {
                return foundIndex;
            }

            if (validateNewString) {
                CoerceValueHelper.ValidateSharedStringLength(text, nameof(text));
            }

            // Add new string
            int newIndex = tableCount;
            AppendSharedStringItem(sharedStringTable, text);
            _sharedStringTableCount = newIndex + 1;
            _sharedStringTableDirty = true;
            MarkPackageDirty();
            _sharedStringCache[text] = newIndex;

            return newIndex;
        }

        private int GetSharedStringIndexCore(string text, bool validateNewString, out bool containsLineBreak) {
            if (_sharedStringCache.TryGetValue(text, out int cachedIndex)) {
                containsLineBreak = GetCachedOrComputeSharedStringLineBreak(text);
                return cachedIndex;
            }

            OfficeXmlNode sharedStringTable = SharedStringRoot;
            int tableCount = EnsureSharedStringCacheAndCount(sharedStringTable);

            if (_sharedStringCache.TryGetValue(text, out int foundIndex)) {
                containsLineBreak = GetCachedOrComputeSharedStringLineBreak(text);
                return foundIndex;
            }

            if (validateNewString) {
                CoerceValueHelper.ValidateSharedStringLength(text, nameof(text));
            }

            containsLineBreak = ContainsLineBreak(text);

            int newIndex = tableCount;
            AppendSharedStringItem(sharedStringTable, text);
            _sharedStringTableCount = newIndex + 1;
            _sharedStringTableDirty = true;
            MarkPackageDirty();
            _sharedStringCache[text] = newIndex;

            return newIndex;
        }

        private bool TryGetExistingSharedStringIndexCore(string text, out int index, out bool containsLineBreak, out int sharedStringCount) {
            if (_sharedStringCache.TryGetValue(text, out index)) {
                containsLineBreak = GetCachedOrComputeSharedStringLineBreak(text);
                sharedStringCount = _sharedStringTableCount >= 0 ? _sharedStringTableCount : _sharedStringCache.Count;
                return true;
            }

            if (_sharedStringPart.Exists && _sharedStringTableCount >= 0) {
                index = -1;
                containsLineBreak = false;
                sharedStringCount = _sharedStringTableCount;
                return false;
            }

            ExcelPartRef sharedStringTablePart = _sharedStringPart.Exists
                ? _sharedStringPart
                : ExcelPartRef.Workbook(this).FirstPartOfKind(ExcelPartKind.SharedStrings);
            OfficeXmlNode sharedStringTable = sharedStringTablePart.Root;
            if (sharedStringTable.IsNone) {
                index = -1;
                containsLineBreak = false;
                sharedStringCount = 0;
                return false;
            }

            _sharedStringPart = sharedStringTablePart;
            sharedStringCount = EnsureSharedStringCacheAndCount(sharedStringTable);
            if (_sharedStringCache.TryGetValue(text, out index)) {
                containsLineBreak = GetCachedOrComputeSharedStringLineBreak(text);
                return true;
            }

            index = -1;
            containsLineBreak = false;
            return false;
        }

        private bool TryGetOrAddSharedStringIndexBelowLimitCore(string text, int addLimit, bool validateNewString, out int index, out bool containsLineBreak) {
            if (_sharedStringCache.TryGetValue(text, out index)) {
                containsLineBreak = GetCachedOrComputeSharedStringLineBreak(text);
                return true;
            }

            OfficeXmlNode sharedStringTable = SharedStringRoot;
            int tableCount = EnsureSharedStringCacheAndCount(sharedStringTable);
            if (_sharedStringCache.TryGetValue(text, out index)) {
                containsLineBreak = GetCachedOrComputeSharedStringLineBreak(text);
                return true;
            }

            if (tableCount >= addLimit) {
                index = -1;
                containsLineBreak = ContainsLineBreak(text);
                return false;
            }

            if (validateNewString) {
                CoerceValueHelper.ValidateSharedStringLength(text, nameof(text));
            }

            containsLineBreak = ContainsLineBreak(text);
            index = tableCount;
            AppendSharedStringItem(sharedStringTable, text);
            _sharedStringTableCount = index + 1;
            _sharedStringTableDirty = true;
            MarkPackageDirty();
            _sharedStringCache[text] = index;
            return true;
        }

        private bool GetCachedOrComputeSharedStringLineBreak(string text) {
            if (_sharedStringLineBreakCache != null
                && _sharedStringLineBreakCache.TryGetValue(text, out bool containsLineBreak)) {
                return containsLineBreak;
            }

            containsLineBreak = ContainsLineBreak(text);
            if (text.Length >= 16) {
                (_sharedStringLineBreakCache ??= new Dictionary<string, bool>(StringComparer.Ordinal))[text] = containsLineBreak;
            }

            return containsLineBreak;
        }

        /// <summary>
        /// The number of items in the shared string table, which is added when the workbook has none. Adding and counting it
        /// take the write lock together, so neither replaces the table or the count of a cell write on another thread.
        /// </summary>
        internal int SharedStringCount =>
            Locking.ExecuteWrite(EnsureLock(), () => EnsureSharedStringCacheAndCount(SharedStringRoot));

        private static bool ContainsLineBreak(string text) {
            return text.IndexOf('\n') >= 0 || text.IndexOf('\r') >= 0;
        }

        /// <summary>
        /// Replaces the text of every shared string cell with its index in the workbook's table, adding new texts in the
        /// order they first occur. The caller holds the document write lock.
        /// </summary>
        internal void ReplaceTextsWithSharedStringIndexes((int Row, int Col, string Val, ExcelCellValueType Type)[] prepared) {
            lock (_sharedStringLock) {
                OfficeXmlNode sharedStringTable = default;
                bool changed = false;
                for (int i = 0; i < prepared.Length; i++) {
                    ref var cell = ref prepared[i];
                    if (cell.Type != ExcelCellValueType.SharedString) continue;
                    if (sharedStringTable.IsNone) {
                        sharedStringTable = SharedStringRoot;
                        EnsureSharedStringCacheAndCount(sharedStringTable);
                    }

                    if (!_sharedStringCache.TryGetValue(cell.Val, out int index)) {
                        index = _sharedStringTableCount;
                        AppendSharedStringItem(sharedStringTable, cell.Val);
                        _sharedStringCache[cell.Val] = index;
                        _sharedStringTableCount = index + 1;
                        changed = true;
                    }

                    cell.Val = SharedStringIndexText.Get(index);
                }

                if (changed) {
                    _sharedStringTableDirty = true;
                    MarkPackageDirty();
                }
            }
        }

        /// <summary>Appends a plain-text item; edge whitespace keeps <c>xml:space="preserve"</c>.</summary>
        private static void AppendSharedStringItem(OfficeXmlNode table, string text) {
            OfficeXmlNode item = table.Append(table.CreateElement(SpreadsheetML, "si"));
            OfficeXmlNode value = item.Append(item.CreateElement(SpreadsheetML, "t"));
            value.SetInnerText(ExcelSanitizer.EncodeXString(text));
            if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1]))) {
                value.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            }
        }

        internal int[] GetSharedStringIndexArray(IReadOnlyList<string> texts, bool assumeDistinct = false) {
            ArgumentNullException.ThrowIfNull(texts);

            if (texts.Count == 0) {
                return Array.Empty<int>();
            }

            lock (_sharedStringLock) {
                OfficeXmlNode sharedStringTable = SharedStringRoot;
                int tableCount = EnsureSharedStringCacheAndCount(sharedStringTable);
                var result = new int[texts.Count];
                Dictionary<string, int>? localIndexes = assumeDistinct
                    ? null
                    : new Dictionary<string, int>(texts.Count, StringComparer.Ordinal);
                bool changed = false;

                for (int i = 0; i < texts.Count; i++) {
                    string text = texts[i];
                    if (localIndexes != null && localIndexes.TryGetValue(text, out int duplicateIndex)) {
                        result[i] = duplicateIndex;
                        continue;
                    }

                    if (!_sharedStringCache.TryGetValue(text, out int sharedStringIndex)) {
                        sharedStringIndex = tableCount++;
                        AppendSharedStringItem(sharedStringTable, text);
                        _sharedStringCache[text] = sharedStringIndex;
                        changed = true;
                    }

                    result[i] = sharedStringIndex;
                    localIndexes?.Add(text, sharedStringIndex);
                }

                _sharedStringTableCount = tableCount;

                if (changed) {
                    _sharedStringTableDirty = true;
                    MarkPackageDirty();
                }

                return result;
            }
        }

        private int EnsureSharedStringCacheAndCount(OfficeXmlNode sharedStringTable) {
            // A table containing only runs or phonetics has a complete, empty plain-text index.
            if (_sharedStringTableCount < 0) {
#if NET
                // Sized once from the table's declared unique count, bounded by the items it holds, so a large table
                // is not rehashed as it loads and a wrong declaration cannot reserve more than the table needs.
                uint declared = sharedStringTable.UInt32Attribute("uniqueCount") ?? sharedStringTable.UInt32Attribute("count") ?? 0U;
                if (declared > 16U) {
                    int items = sharedStringTable.Children(SpreadsheetML, "si").Count;
                    _sharedStringCache.EnsureCapacity((int)Math.Min(declared, (uint)items));
                }
#endif
                int idx = 0;
                foreach (OfficeXmlNode item in sharedStringTable.Children(SpreadsheetML, "si")) {
                    OfficeXmlNode text = item.Child(SpreadsheetML, "t");
                    if (text.Exists && item.Child(SpreadsheetML, "r").IsNone && item.Child(SpreadsheetML, "rPh").IsNone) {
                        _sharedStringCache[ExcelSanitizer.DecodeXString(text.InnerText)] = idx;
                    }
                    idx++;
                }

                _sharedStringTableCount = idx;
            }

            return _sharedStringTableCount;
        }
    }
}
