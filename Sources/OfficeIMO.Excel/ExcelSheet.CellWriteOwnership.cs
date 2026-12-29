using System.Xml;
using System.Security.Cryptography;
using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private int _tableSchemaHeaderWriteDepth;

        // Cell writes consult the worksheet's small relationship list before scanning any table parts.
        private OfficeXmlNode TableRelationshipList => WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "tableParts");

        // Every cell write asks this, so a worksheet without tables keeps that answer until its metadata changes.
        private TablelessMetadata? _tableless;

        private bool HasTableDefinitions {
#if NETCOREAPP3_0_OR_GREATER
            [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
            get {
                OfficeXmlNode metadata = WorksheetMetadataRoot;
                if (_tableless is { } known && known.Tree == metadata.Tree && known.Version == metadata.Tree?.Version) return false;
                if (TableRelationshipList.Child(OfficeXmlNamespaces.SpreadsheetML, "tablePart").Exists) return true;
                if (metadata.Tree is { } tree) _tableless = new TablelessMetadata(tree, tree.Version);
                return false;
            }
        }

        /// <summary>
        /// Whether earlier checks found no table and no dynamic array on this sheet and its metadata has not changed since.
        /// False only means that they have to run again.
        /// </summary>
        private bool IsKnownWithoutTablesOrDynamicArrays() =>
            _tableless is { } known
            && _sheetDataCache is { } grid
            && (_worksheetGridAttachment?.Grid is not { } attached || ReferenceEquals(attached, grid))
            && known.Tree == grid.Metadata.Tree && known.Version == known.Tree.Version
            && _spillOwnership is { WriteIndexInitialized: true, WriteRanges.Count: 0 };

        private sealed class TablelessMetadata(OfficeXmlTree tree, int version) {
            internal OfficeXmlTree Tree { get; } = tree;
            internal int Version { get; } = version;
        }

        private (string Id, ExcelPartRef Part)[]? _tableDefinitionParts;
        private OfficeXmlNode _tableDefinitionPartsList;
        private int _tableDefinitionPartsListCount;

        /// <summary>Reuses the table relationships while the worksheet list and those relationships are current.</summary>
        private (string Id, ExcelPartRef Part)[] GetTableDefinitionParts() {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode list = TableRelationshipList;
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            int count = 0;
            foreach (OfficeXmlNode _ in list.Children(spreadsheet, "tablePart")) count++;
            var cached = _tableDefinitionParts;
            if (cached != null && list.Equals(_tableDefinitionPartsList) && count == _tableDefinitionPartsListCount) {
                bool current = true;
                foreach ((string id, ExcelPartRef part) in cached) {
                    if (worksheet.GetPartById(id).Equals(part)) continue;
                    current = false;
                    break;
                }
                if (current) return cached;
            }

            var parts = new List<(string Id, ExcelPartRef Part)>(count);
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode model in list.Children(spreadsheet, "tablePart")) {
                if (model.Attribute(OfficeXmlNamespaces.Relationships, "id") is not string id || !seen.Add(id)) continue;
                ExcelPartRef part = worksheet.GetPartById(id);
                if (part.Kind == ExcelPartKind.Table) parts.Add((id, part));
            }

            var result = parts.ToArray();
            _tableDefinitionParts = result;
            _tableDefinitionPartsList = list;
            _tableDefinitionPartsListCount = count;
            return result;
        }

        /// <summary>
        /// Every cell write asks whether it lands on a table header, and every new table checks the others for overlap,
        /// so the tables of a worksheet are indexed: header rows by row, every range, the tablePart ids and the widest
        /// column. The index belongs to the worksheet part and serves while the tableParts list and its last child are
        /// unchanged and no table range, header count or table part has changed since it was built; code that changes
        /// those calls <see cref="ExcelDocument.InvalidateTableLayouts"/>, and a new table is appended to it. A remembered
        /// table is confirmed against the live one. Once the package is handed out for direct editing, lookups scan.
        /// </summary>
        private sealed class TableHeaderIndex {
            private readonly Dictionary<int, (OfficeXmlNode Table, string Reference, int Left, int Right)[]> _rows = new();
            private readonly List<TableLayoutEntry> _tables = new();
            private readonly HashSet<string> _tablePartIds = new(StringComparer.Ordinal);
            private int _lastColumn;
            private OfficeXmlTree? _checkedTree;
            private int _checkedVersion;

            internal TableHeaderIndex(int epoch, OfficeXmlNode list, (string Id, ExcelPartRef Part)[] parts) {
                Epoch = epoch;
                List = list;
                LastChild = list.LastChild;
                foreach ((_, ExcelPartRef part) in parts) {
                    OfficeXmlNode table = part.Root;
                    if (table.Exists) Add(table);
                }
                foreach (OfficeXmlNode tablePart in list.Children(OfficeXmlNamespaces.SpreadsheetML, "tablePart")) {
                    if (tablePart.Attribute(OfficeXmlNamespaces.Relationships, "id") is string id) _tablePartIds.Add(id);
                }
            }

            internal int Epoch { get; private set; }
            internal OfficeXmlNode List { get; private set; }
            internal OfficeXmlNode LastChild { get; private set; }

            /// <summary>Takes a table that was just added under the write lock, so the index stays current.</summary>
            internal void Append(OfficeXmlNode table, string? tablePartId, int epoch, OfficeXmlNode list) {
                Add(table);
                if (tablePartId != null) _tablePartIds.Add(tablePartId);
                Epoch = epoch;
                List = list;
                LastChild = list.LastChild;
            }

            /// <summary>Notes that the index was found current for the worksheet metadata as it is now.</summary>
            internal void NoteChecked(OfficeXmlNode metadata) {
                _checkedVersion = metadata.Tree!.Version;
                _checkedTree = metadata.Tree;
            }

            /// <summary>Whether the index was found current already and nothing it depends on has changed since.</summary>
            internal bool IsCheckedFor(OfficeXmlNode metadata, int epoch) =>
                Epoch == epoch && _checkedTree != null && _checkedTree == metadata.Tree && _checkedVersion == metadata.Tree.Version;

            internal bool ContainsTablePart(string id) => _tablePartIds.Contains(id);

            private void Add(OfficeXmlNode table) {
                string? reference = table.Attribute("ref");
                if (reference == null) return;
                bool strict = ExcelA1.TryParseStrictRange(reference, out int strictTop, out int strictLeft, out int strictBottom, out int strictRight);
                bool parsed = ExcelA1.TryParseRange(reference, out int top, out int left, out _, out int right);
                _tables.Add(new TableLayoutEntry(table, reference, strict, strictTop, strictLeft, strictBottom, strictRight));
                if (parsed && right > _lastColumn) _lastColumn = right;
                if (!parsed || (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) == 0U) return;
                var entry = (table, reference, left, right);
                _rows[top] = _rows.TryGetValue(top, out var existing) ? existing.Concat(new[] { entry }).ToArray() : new[] { entry };
            }

            /// <summary>True or false when the index answers, null when a remembered table changed and it must be rebuilt.</summary>
            internal bool? Find(int row, int column, out OfficeXmlNode table, out int headerIndex) {
                table = default;
                headerIndex = -1;
                if (!_rows.TryGetValue(row, out var entries)) return false;
                foreach (var entry in entries) {
                    if (!string.Equals(entry.Table.Attribute("ref"), entry.Reference, StringComparison.Ordinal)
                        || (ReadLayoutUInt32(entry.Table, "headerRowCount") ?? 1U) == 0U) return null;
                    if (column < entry.Left || column > entry.Right) continue;
                    table = entry.Table;
                    headerIndex = column - entry.Left;
                    return true;
                }
                return false;
            }

            /// <summary>
            /// Whether a strictly parsed table range overlaps the given cells; null when the overlapping table changed.
            /// Range edits retire the index through the layout epoch, so only a hit is confirmed against the live table.
            /// </summary>
            internal bool? Overlaps(int top, int left, int bottom, int right) {
                foreach (TableLayoutEntry entry in _tables) {
                    if (entry.Strict && left <= entry.StrictRight && right >= entry.StrictLeft
                        && top <= entry.StrictBottom && bottom >= entry.StrictTop) return entry.IsCurrent ? true : null;
                }
                return false;
            }

            /// <summary>The right-most column any table reaches.</summary>
            internal int LastColumn => _lastColumn;

            private readonly struct TableLayoutEntry {
                internal TableLayoutEntry(OfficeXmlNode table, string reference, bool strict, int strictTop, int strictLeft, int strictBottom, int strictRight) {
                    Table = table;
                    Reference = reference;
                    Strict = strict;
                    StrictTop = strictTop;
                    StrictLeft = strictLeft;
                    StrictBottom = strictBottom;
                    StrictRight = strictRight;
                }

                internal OfficeXmlNode Table { get; }
                internal string Reference { get; }
                internal bool Strict { get; }
                internal int StrictTop { get; }
                internal int StrictLeft { get; }
                internal int StrictBottom { get; }
                internal int StrictRight { get; }
                internal bool IsCurrent => string.Equals(Table.Attribute("ref"), Reference, StringComparison.Ordinal);
            }
        }

        /// <summary>Gets the worksheet's table index, rebuilding it when tables changed.</summary>
        private TableHeaderIndex? GetCurrentTableLayout() {
            OfficeXmlNode list = TableRelationshipList;
            int epoch = _excelDocument.TableLayoutEpoch;
            TableHeaderIndex? index = Persistence.TableHeaders;
            if (index == null || index.Epoch != epoch || !index.List.Equals(list)
                || !index.LastChild.Equals(list.LastChild)) {
                index = new TableHeaderIndex(epoch, list, GetTableDefinitionParts());
                Persistence.TableHeaders = index;
            }
            index.NoteChecked(WorksheetMetadataRoot);
            return index;
        }

#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        private bool TryGetTableHeader(int row, int column, out OfficeXmlNode table, out int headerIndex) {
            table = default;
            headerIndex = -1;
            TableHeaderIndex? index = Persistence.TableHeaders;
            if (index == null || !index.IsCheckedFor(WorksheetMetadataRoot, _excelDocument.TableLayoutEpoch)) {
                if (!HasTableDefinitions) return false;
                index = GetCurrentTableLayout();
            }
            if (index != null) {
                bool? found = index.Find(row, column, out table, out headerIndex);
                if (found.HasValue) return found.Value;
                Persistence.TableHeaders = null;
            }
            foreach ((_, ExcelPartRef part) in GetTableDefinitionParts()) {
                OfficeXmlNode candidate = part.Root;
                if (candidate.IsNone || (ReadLayoutUInt32(candidate, "headerRowCount") ?? 1U) == 0U
                    || !ExcelA1.TryParseRange(candidate.Attribute("ref") ?? string.Empty,
                        out int top, out int left, out _, out int right)
                    || row != top || column < left || column > right) continue;
                table = candidate;
                headerIndex = column - left;
                return true;
            }
            return false;
        }

        /// <summary>
        /// Routes a header through the schema owner; its own physical writes do not reenter it.
        /// </summary>
        private bool TrySetTableHeaderValue(int row, int column, object? value) {
            if (_tableSchemaHeaderWriteDepth > 0) return false;
            if (!TryGetTableHeader(row, column, out OfficeXmlNode table, out int index)) return false;
            SetTableHeaderValue(table, index, value);
            return true;
        }

        /// <summary>Writes a literal header whose schema owner already validated its name and planned range.</summary>
        private void WriteOwnedTableSchemaHeader(int row, int column, string name) {
            _tableSchemaHeaderWriteDepth++;
            try { CellValueCoreNoMaterialize(row, column, name); }
            finally { _tableSchemaHeaderWriteDepth--; }
        }

        private string SetTableHeaderValue(OfficeXmlNode table, int index, object? value) {
            EnsureTableHeaderWritable(table, index);
            string[] names = GetTableColumnNames(table, 0).ToArray();
            if (index >= names.Length) throw new InvalidOperationException("The table header has no matching schema column.");
            names[index] = GetTableHeaderValueText(value);
            return SetTableSchema(table.Attribute("name") ?? table.Attribute("ref")!, names)[index].Name;
        }

        /// <summary>Uses the cell coercer's invariant text, as table creation does, without adding shared strings.</summary>
        private string GetTableHeaderValueText(object? value) => CoerceValueHelper.Coerce(
            value,
            static text => text,
            _excelDocument.EffectiveDateTimeOffsetWriteStrategy,
            _excelDocument.DateSystem).cellValue;

        private void EnsureTableHeaderWritable(OfficeXmlNode table, int index) {
            var bounds = ExcelA1.ParseRange(table.Attribute("ref")!);
            EnsureDynamicArrayCellWritable(bounds.r1, bounds.c1 + index);
        }

        /// <summary>Non-schema payloads cannot replace the literal names that own table columns.</summary>
        private void EnsureCellPayloadWritable(int row, int column) {
            EnsureDynamicArrayCellWritable(row, column);
            if (_tableSchemaHeaderWriteDepth == 0 && !_materializingPendingCellValueDirectSaveBuffer
                && !_excelDocument.IsMaterializingDeferredDataSetImport
                && TryGetTableHeader(row, column, out _, out _))
                throw new InvalidOperationException("Table headers require literal column names. Use SetValue, SetRichText or SetTableSchema to change a header.");
        }

        private bool RangeContainsTableHeader(int top, int left, int bottom, int right) {
            if (!HasTableDefinitions) return false;
            foreach ((_, ExcelPartRef part) in GetTableDefinitionParts()) {
                OfficeXmlNode table = part.Root;
                if (table.IsNone || (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) == 0U
                    || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty,
                        out int headerRow, out int firstColumn, out _, out int lastColumn)) continue;
                if (headerRow >= top && headerRow <= bottom && firstColumn <= right && lastColumn >= left) return true;
            }
            return false;
        }

        private void EnsureTableHeaderFormulaRangeWritable(int top, int left, int bottom, int right) {
            if (RangeContainsTableHeader(top, left, bottom, right))
                throw new InvalidOperationException("An array formula cannot replace literal table-column headers.");
        }

        private bool FormulaTargetsTableHeader(ExcelGridCell cell) {
            if (!HasTableDefinitions) return false;
            bool mayBeHeader = true;
            if (string.IsNullOrEmpty(cell.Reference) && cell.Row is ExcelGridRow parent
                && parent.RowIndex is uint nativeRow && nativeRow > 0U && nativeRow <= ExcelA1.MaxRows) {
                mayBeHeader = RangeContainsTableHeader((int)nativeRow, 1, (int)nativeRow, ExcelA1.MaxColumns);
            }
            if (mayBeHeader && TryGetEffectiveCellCoordinates(cell, out int row, out int column)
                && TryGetTableHeader(row, column, out _, out _)) return true;
            ExcelGridFormula? formula = ExcelWorksheetScan.FindFormula(cell);
            return formula?.FormulaType == ExcelFormulaKind.Array
                && TryFixedArrayBounds(formula.Reference ?? string.Empty,
                    out int top, out int left, out int bottom, out int right)
                && RangeContainsTableHeader(top, left, bottom, right);
        }

        /// <summary>Protects schema labels when removing a formula array cache.</summary>
        private void EnsureTableHeaderValuesNotCleared(int top, int left, int bottom, int right) {
            if (RangeContainsTableHeader(top, left, bottom, right))
                throw new ArgumentException("An array cache cannot erase table column labels. Replace the table header with a literal name first.");
        }

        /// <summary>Renames the schema while retaining rich-run properties and canonical trimming.</summary>
        private void PrepareTableHeaderRichText(int row, int column, OfficeXmlNode inline) {
            if (!TryGetTableHeader(row, column, out OfficeXmlNode table, out int index)) return;
            OfficeXmlNode[] nodes = EnumerateRichTextNodes(inline).ToArray();
            string[] segments = nodes.Select(node => Utilities.ExcelSanitizer.DecodeXString(node.InnerText)).ToArray();
            string text = string.Concat(segments);
            string name = SetTableHeaderValue(table, index, text);
            if (string.Equals(text, name, StringComparison.Ordinal)) return;
            int first = text.Length - text.TrimStart().Length;
            int last = first + name.Length;
            int offset = 0;
            for (int part = 0; part < nodes.Length; part++) {
                string segment = segments[part];
                int start = Math.Min(segment.Length, Math.Max(0, first - offset));
                int end = Math.Min(segment.Length, Math.Max(start, last - offset));
                nodes[part].SetInnerText(Utilities.ExcelSanitizer.EncodeXString(segment.Substring(start, end - start)));
                offset += segment.Length;
            }
        }

        /// <summary>
        /// Resolves a bulk write's final header names together, so swaps use one canonical
        /// schema rewrite. The prepared writer then receives those same normalized text values.
        /// </summary>
        private IReadOnlyList<(int Row, int Column, object Value)> PrepareTableHeaderValueWrites(
            IReadOnlyList<(int Row, int Column, object Value)> source,
            CancellationToken cancellationToken) {
            if (!HasTableDefinitions) return source;
            return Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                (int Row, int Column, object Value)[]? normalized = null;
                var schemas = new List<(OfficeXmlNode Table, string[] Names)>();
                foreach ((_, ExcelPartRef part) in GetTableDefinitionParts()) {
                    OfficeXmlNode table = part.Root;
                    if (table.IsNone || (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) == 0U
                        || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty,
                            out int top, out int left, out _, out int right)) continue;
                    string[]? names = null;
                    for (int index = 0; index < source.Count; index++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        var item = source[index];
                        if (item.Row != top || item.Column < left || item.Column > right) continue;
                        EnsureDynamicArrayCellWritable(item.Row, item.Column);
                        names ??= GetTableColumnNames(table, right - left + 1).ToArray();
                        int headerIndex = item.Column - left;
                        if (headerIndex >= names.Length) throw new InvalidOperationException("The table header has no matching schema column.");
                        names[headerIndex] = GetTableHeaderValueText(item.Value);
                    }
                    if (names == null) continue;
                    names = ValidateTableColumnNames(names);
                    normalized ??= source.ToArray();
                    for (int index = 0; index < source.Count; index++) {
                        var item = source[index];
                        if (item.Row == top && item.Column >= left && item.Column <= right)
                            normalized[index] = (item.Row, item.Column, names[item.Column - left]);
                    }
                    schemas.Add((table, names));
                }
                foreach (var schema in schemas) {
                    cancellationToken.ThrowIfCancellationRequested();
                    SetTableSchema(schema.Table.Attribute("name") ?? schema.Table.Attribute("ref")!, schema.Names);
                }
                return (IReadOnlyList<(int Row, int Column, object Value)>?)normalized ?? source;
            });
        }
    }
}

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private sealed class DynamicSpillOwnership {
            internal static readonly ConditionalWeakTable<object, DynamicSpillOwnership> ByPart = new();

            internal readonly Dictionary<long, DynamicSpillCacheSnapshot> Cells =
                new Dictionary<long, DynamicSpillCacheSnapshot>();
            internal bool WriteIndexInitialized;
            internal readonly List<(int Top, int Left, int Bottom, int Right)> WriteRanges =
                new List<(int Top, int Left, int Bottom, int Right)>();
            internal bool OriginalFingerprintAttempted;
            internal byte[]? OriginalFingerprint;
            internal bool OriginalScanAttempted;
            // The worksheet tree the grid attached when it read the stored part; see OpenOriginalWorksheetRead.
            internal OfficeXmlTree? StoredShellTree;
            internal readonly HashSet<long> WrittenOwners = new HashSet<long>();
        }

        private DynamicSpillOwnership? _spillOwnership;

        private DynamicSpillOwnership SpillOwnership => _spillOwnership ??= DynamicSpillOwnership.ByPart.GetOrCreateValue(ExcelPartRef.WorksheetForMetadata(this).Identity!);

        private Dictionary<long, DynamicSpillCacheSnapshot> DynamicSpillCacheSnapshots =>
            SpillOwnership.Cells;

        private sealed class DynamicSpillCacheSnapshot {
            internal ExcelCellValueType? Type;
            internal string? Value;
            internal uint? ValueMetaIndex;
            internal ExcelFormulaCell SourceCell;
        }

        private static DynamicSpillCacheSnapshot SnapshotDynamicSpillCell(ExcelFormulaCell cell) => new DynamicSpillCacheSnapshot {
            Type = cell.ValueType,
            Value = cell.ValueText,
            ValueMetaIndex = cell.ValueMetaIndex,
            SourceCell = cell
        };

        private static bool MatchesDynamicSpillSnapshot(ExcelFormulaCell cell, DynamicSpillCacheSnapshot snapshot) =>
            cell.ValueType == snapshot.Type
            && string.Equals(cell.ValueText, snapshot.Value, StringComparison.Ordinal)
            && cell.ValueMetaIndex == snapshot.ValueMetaIndex;

        private void InvalidateDynamicArrayWriteIndex() => SpillOwnership.WriteIndexInitialized = false;

        private void EnsureDynamicArrayWriteIndex() {
            DynamicSpillOwnership ownership = SpillOwnership;
            if (ownership.WriteIndexInitialized) return;
            ownership.WriteRanges.Clear();
            if (_excelDocument.HasCellMetadataPart) {
                ExcelCellMetadataIndex? metadata = _excelDocument.FormulaWorkbookModel.CellMetadata;
                foreach (ExcelFormulaCell cell in EnumerateFormulaCells()) {
                    if (cell.FormulaKind != ExcelFormulaKind.Array
                        || !cell.HasCellMetaIndex
                        || ExcelCellMetadataIndex.ArrayInfo(cell, metadata)?.IsDynamic != true
                        || !TryFixedArrayBounds(cell.FormulaReference ?? string.Empty,
                            out int top, out int left, out int bottom, out int right)) continue;
                    ownership.WriteRanges.Add((top, left, bottom, right));
                }
            }
            ownership.WriteIndexInitialized = true;
        }

        private void EnsureDynamicArrayCellWritable(int row, int column) {
            EnsureDynamicArrayWriteIndex();
            List<(int Top, int Left, int Bottom, int Right)> ranges = SpillOwnership.WriteRanges;
            for (int i = 0; i < ranges.Count; i++) {
                var range = ranges[i];
                if (row >= range.Top && row <= range.Bottom && column >= range.Left && column <= range.Right)
                    throw new InvalidOperationException($"Cell '{ExcelA1.CellReference(row, column)}' belongs to a dynamic array; clear its array formula first.");
            }
        }

        internal ExcelGridCell GetWritableValueCell(int row, int column) {
            EnsureCellPayloadWritable(row, column);
            return GetCell(row, column);
        }

        private void EnsureDynamicArrayRangeWritable(int top, int left, int bottom, int right) {
            EnsureDynamicArrayWriteIndex();
            if (SpillOwnership.WriteRanges.Any(range =>
                RangesOverlapInclusive((top, left, bottom, right), range)))
                throw new InvalidOperationException("The range overlaps a dynamic array; clear its array formula first.");
        }

        private void WriteDynamicArrayFormulaCache(DynamicArrayPlan plan) {
            ExcelFormulaSheetModel sheet = FormulaModel;
            ExcelFormulaCell anchor = plan.Owner.Cell;
            ExcelFormulaCellRecord anchorRecord = anchor.Record!;
            SpillOwnership.WrittenOwners.Add(DynamicCellKey(plan.Owner.Top, plan.Owner.Left));
            string? previousReference = anchor.FormulaReference;
            if (plan.ErrorSubtype != 0) {
                anchorRecord.SetFormulaReference(anchor.Reference!);
                TryWriteRichFormulaError(anchor, "#SPILL!", plan);
            } else {
                FormulaArrayValue array = plan.Array!;
                anchorRecord.SetFormulaReference(ExcelA1.CellReference(plan.Top, plan.Left) + ":"
                    + ExcelA1.CellReference(plan.Bottom, plan.Right));
                for (int row = plan.Top; row <= plan.Bottom; row++) {
                    for (int column = plan.Left; column <= plan.Right; column++) {
                        bool isAnchor = row == plan.Top && column == plan.Left;
                        ExcelFormulaCellRecord record = isAnchor ? anchorRecord : sheet.GetOrCreate(row, column);
                        record.ClearInlineString();
                        record.ClearValueMetaIndex();
                        var cell = new ExcelFormulaCell(record);
                        SetFormulaCachedValue(cell, array.Values[(row - plan.Top) * array.Columns + column - plan.Left]);
                        if (!isAnchor) DynamicSpillCacheSnapshots[DynamicCellKey(row, column)] = SnapshotDynamicSpillCell(cell);
                    }
                }
            }

            FixedArraySheetIndex index = GetFixedArraySheetIndex();
            for (int row = plan.Owner.Top; row <= plan.Owner.Bottom; row++) {
                for (int column = plan.Owner.Left; column <= plan.Owner.Right; column++) {
                    if (row == plan.Owner.Top && column == plan.Owner.Left) continue;
                    if (plan.Array != null && row <= plan.Bottom && column <= plan.Right) continue;
                    long key = DynamicCellKey(row, column);
                    if (index.DynamicCells.ContainsKey(key)) continue;
                    if (!index.Cells.TryGetValue(key, out ExcelFormulaCell cell) || !IsOwnedDynamicSpillCachedCell(cell, key)) continue;
                    ExcelFormulaCellRecord record = cell.Record!;
                    if (IsNativeVolatileSpillCacheMarker(cell)) GridCell(cell).CellFormula?.Remove();
                    record.SetValue(null, null);
                    record.ClearInlineString();
                    record.ClearValueMetaIndex();
                    DynamicSpillCacheSnapshots.Remove(key);
                    sheet.RemoveIfEmpty(record);
                }
            }
            if (!string.Equals(previousReference, anchor.FormulaReference, StringComparison.Ordinal))
                InvalidateDynamicArrayWriteIndex();
        }

        private bool IsDynamicSpillObstacle(FixedArrayOwner owner, ExcelFormulaCell cell, int row, int column,
            FormulaArgumentValue expected) {
            if (row >= owner.Top && row <= owner.Bottom && column >= owner.Left && column <= owner.Right)
                return !IsOwnedDynamicSpillCachedCell(cell, DynamicCellKey(row, column), expected);
            return cell.HasContent;
        }

        // Excel writes a formula element with no expression and ca="1" on some
        // volatile spill children. It carries a recalculation flag, not a formula.
        private static bool IsNativeVolatileSpillCacheMarker(ExcelFormulaCell cell) =>
            cell.CalculateCell == true && cell.FormulaKind == ExcelFormulaKind.Normal
            && cell.FormulaReference == null && cell.SharedIndex == null && string.IsNullOrEmpty(cell.FormulaText);

        private bool IsOwnedDynamicSpillCachedCell(ExcelFormulaCell cell, long key, FormulaArgumentValue? expected = null) {
            if (cell.HasFormula && !IsNativeVolatileSpillCacheMarker(cell) || cell.HasCellMetaIndex || cell.HasInlineString)
                return false;
            // An explicitly cleared child has no content that can block the spill.
            if (!cell.HasValue && cell.ValueMetaIndex == null) return true;
            if (DynamicSpillCacheSnapshots.TryGetValue(key, out DynamicSpillCacheSnapshot? snapshot))
                return MatchesDynamicSpillSnapshot(cell, snapshot);
            if (expected == null) return false;
            FormulaArgumentValue value = expected.Value;
            if (value.IsError)
                return cell.ValueType == ExcelCellValueType.Error
                    && cell.Record!.ResolveRichValueError(cell.ValueText) == value.ErrorCode;
            if (cell.ValueMetaIndex != null) return false;
            if (value.IsBoolean)
                return cell.ValueType == ExcelCellValueType.Boolean
                    && cell.ValueText == (value.Number == 0 ? "0" : "1");
            if (value.Number.HasValue)
                return cell.ValueType is null or ExcelCellValueType.Number
                    && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(cell.ValueText, System.Globalization.NumberStyles.Float,
                        System.Globalization.CultureInfo.InvariantCulture, out double numeric)
                    && numeric == value.Number.Value;
            if (value.Text == null || !cell.Record!.TryGetPosition(out int row, out int column)) return false;
            string text = FormulaModel.ReadValue(row, column).CachedText ?? string.Empty;
            return string.Equals(text, value.Text, StringComparison.Ordinal);
        }

    }
}

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const long MaxOriginalDynamicSpillXmlBytes = 64L * 1024 * 1024;
        private const string SpreadsheetMainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string StrictSpreadsheetMainNamespace = "http://purl.oclc.org/ooxml/spreadsheetml/main";

        internal void CaptureOriginalDynamicSpillFingerprintIfSafe() {
            // Workbook-only edits leave this part untouched. Once its root is loaded or its bytes are replaced,
            // prior edits are ambiguous.
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
            if (!part.IsRootLoaded && part.IsStored)
                CaptureOriginalDynamicSpillFingerprint();
        }

        /// <summary>Records the tree the grid attached while the worksheet part still held its stored content.</summary>
        private void RememberStoredWorksheetShell(OfficeXmlNode shell) {
            if (shell.Tree is { } tree
                && DynamicSpillOwnership.ByPart.TryGetValue(ExcelPartRef.WorksheetForMetadata(this).Identity!, out DynamicSpillOwnership? ownership)
                && ownership.OriginalFingerprint != null)
                ownership.StoredShellTree = tree;
        }

        // Once the grid owns sheetData, the part's tree holds only the worksheet shell. While the part has not been
        // replaced since then, its stored member is still the content the worksheet was loaded from.
        private Stream OpenOriginalWorksheetRead() {
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
            if (part.IsRootLoaded && (part.IsStored
                || SpillOwnership.StoredShellTree is { } shell && part.HoldsTree(shell))
                && part.OpenStoredRead() is { } stored)
                return stored;
            return part.OpenRead();
        }

        // A fingerprint costs no retained copy of a loaded worksheet. It also prevents a
        // later worksheet-part Save from becoming an accidental ownership baseline.
        private void CaptureOriginalDynamicSpillFingerprint() {
            DynamicSpillOwnership ownership = SpillOwnership;
            lock (ownership) {
                if (ownership.OriginalFingerprintAttempted) return;
                ownership.OriginalFingerprintAttempted = true;
                try {
                    if (!HasDynamicArrayMetadataType()) return;

                    ownership.OriginalFingerprint = ReadBoundedWorksheetFingerprint();
                } catch (Exception ex) when (ex is IOException || ex is InvalidOperationException
                    || ex is InvalidDataException || ex is XmlException) {
                    // The normal formula path still validates metadata; this optional baseline fails closed.
                }
            }
        }

        private bool HasDynamicArrayMetadataType() {
            ExcelPartRef part = ExcelPartRef.Workbook(_excelDocument).FindWorkbookPart(ExcelReadWorkbookParts.Metadata);
            if (part.IsNone) return false;
            if (!part.IsRootLoaded) {
                using Stream source = part.OpenRead();
                ValidateInCellImageMetadataStream(source, MaximumRichValueMetadataBytes, "Cell metadata");
            }
            using Stream stream = part.OpenRead();
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                MaxCharactersInDocument = MaximumRichValueMetadataBytes
            });
            while (reader.Read())
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "metadataType"
                    && IsSpreadsheetMainNamespace(reader.NamespaceURI)
                    && string.Equals(reader.GetAttribute("name"), "XLDAPR", StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        private byte[]? ReadBoundedWorksheetFingerprint() {
            try {
                using Stream stream = OpenOriginalWorksheetRead();
                if (stream.CanSeek && stream.Length > MaxOriginalDynamicSpillXmlBytes) return null;
                // A stored package member decodes as a forward-only stream, so the bound is enforced while hashing.
                using SHA256 sha = SHA256.Create();
                byte[] chunk = new byte[81920];
                long total = 0;
                int read;
                while ((read = stream.Read(chunk, 0, chunk.Length)) > 0) {
                    total += read;
                    if (total > MaxOriginalDynamicSpillXmlBytes) return null;
                    sha.TransformBlock(chunk, 0, read, null, 0);
                }
                sha.TransformFinalBlock(chunk, 0, 0);
                return sha.Hash;
            } catch (Exception ex) when (ex is IOException || ex is InvalidOperationException
                || ex is NotSupportedException) {
                return null;
            }
        }

        private sealed class OriginalDynamicOwnerCaches {
            internal readonly FixedArrayOwner Owner;
            internal readonly Dictionary<long, DynamicSpillCacheSnapshot> Cells =
                new Dictionary<long, DynamicSpillCacheSnapshot>();
            internal readonly HashSet<long> SeenChildren = new HashSet<long>();
            internal bool AnchorSeen;
            internal bool Valid = true;

            internal OriginalDynamicOwnerCaches(FixedArrayOwner owner) => Owner = owner;
        }

        private void TryCaptureOriginalDynamicSpillCaches(FixedArraySheetIndex? sheetIndex = null) {
            DynamicSpillOwnership ownership = SpillOwnership;
            if (ownership.OriginalScanAttempted) return;
            ownership.OriginalScanAttempted = true;
            if (ownership.OriginalFingerprint == null) return;

            byte[]? currentFingerprint = ReadBoundedWorksheetFingerprint();
            if (currentFingerprint == null || !currentFingerprint.SequenceEqual(ownership.OriginalFingerprint))
                return;

            sheetIndex ??= GetFixedArraySheetIndex();

            var anchors = new Dictionary<long, OriginalDynamicOwnerCaches>();
            var children = new Dictionary<long, OriginalDynamicOwnerCaches>();
            var states = new List<OriginalDynamicOwnerCaches>();
            long remainingCells = MaxFormulaArrayCells;
            foreach (FixedArrayOwner owner in sheetIndex.DynamicOwners) {
                long count = (long)(owner.Bottom - owner.Top + 1) * (owner.Right - owner.Left + 1);
                if (ownership.WrittenOwners.Contains(DynamicCellKey(owner.Top, owner.Left))
                    || count < 1 || count > remainingCells) continue;
                remainingCells -= count;
                var state = new OriginalDynamicOwnerCaches(owner);
                states.Add(state);
                long anchorKey = DynamicCellKey(owner.Top, owner.Left);
                if (anchors.ContainsKey(anchorKey) || children.ContainsKey(anchorKey)) return;
                anchors.Add(anchorKey, state);
                for (int row = owner.Top; row <= owner.Bottom; row++)
                    for (int column = owner.Left; column <= owner.Right; column++) {
                        long key = DynamicCellKey(row, column);
                        if (key == anchorKey) continue;
                        if (children.ContainsKey(key) || anchors.ContainsKey(key)) return;
                        children.Add(key, state);
                    }
            }
            if (states.Count == 0 || !ReadOriginalDynamicSpillCells(anchors, children)) return;
            foreach (OriginalDynamicOwnerCaches state in states)
                if (state.Valid && state.AnchorSeen)
                    foreach (var entry in state.Cells)
                        if (!ownership.Cells.ContainsKey(entry.Key)) {
                            if (sheetIndex.Cells.TryGetValue(entry.Key, out ExcelFormulaCell source)) entry.Value.SourceCell = source;
                            ownership.Cells.Add(entry.Key, entry.Value);
                        }
        }

        private bool ReadOriginalDynamicSpillCells(
            Dictionary<long, OriginalDynamicOwnerCaches> anchors,
            Dictionary<long, OriginalDynamicOwnerCaches> children) {
            var buffer = new ExcelPartBuffer();
            try {
                ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
                using (Stream stream = OpenOriginalWorksheetRead()) {
                    if (stream.CanSeek) {
                        if (stream.Length > MaxOriginalDynamicSpillXmlBytes) return false;
                        buffer.ReadFrom(stream);
                    } else {
                        // A stored package member decodes as a forward-only stream, so the bound is enforced while reading.
                        byte[] chunk = new byte[81920];
                        int read;
                        while ((read = stream.Read(chunk, 0, chunk.Length)) > 0) {
                            if (buffer.ContentLength + (long)read > MaxOriginalDynamicSpillXmlBytes) return false;
                            buffer.Write(chunk, 0, read);
                        }
                    }
                }
                var reader = new OfficeXmlPullReader(buffer.Buffer, buffer.ContentLength,
                    processMarkupCompatibility: part.ProcessesMarkupCompatibility);
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                while (reader.Read() && reader.NodeKind != OfficeXmlNodeKind.StartElement) { }
                if (!reader.IsElement(spreadsheet, "worksheet")) return false;
                bool inGrid = false;
                bool inRow = false;
                while (reader.Read()) {
                    if (reader.NodeKind == OfficeXmlNodeKind.EndElement) {
                        if (reader.Depth == 3) inRow = false;
                        if (reader.Depth == 2) inGrid = false;
                        continue;
                    }
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                    if (reader.Depth == 2) {
                        inGrid = reader.IsElement(spreadsheet, "sheetData") && !reader.IsEmptyElement;
                        if (!inGrid) reader.SkipElement();
                        continue;
                    }
                    if (reader.Depth == 3 && inGrid) {
                        inRow = reader.IsElement(spreadsheet, "row") && !reader.IsEmptyElement;
                        if (!inRow) reader.SkipElement();
                        continue;
                    }
                    if (!inRow || reader.Depth != 4 || !reader.IsElement(spreadsheet, "c")) continue;
                    if (!TryParseCellReference(ReadSpillAttribute(reader, "r") ?? string.Empty, out int row, out int column)) continue;
                    long key = DynamicCellKey(row, column);
                    if (anchors.TryGetValue(key, out OriginalDynamicOwnerCaches? anchor)) {
                        if (anchor.AnchorSeen) anchor.Valid = false;
                        anchor.AnchorSeen = true;
                        anchor.Valid &= OriginalDynamicAnchorMatches(reader, anchor.Owner);
                        continue;
                    }
                    if (!children.TryGetValue(key, out OriginalDynamicOwnerCaches? child)) continue;
                    if (!child.SeenChildren.Add(key)) {
                        child.Valid = false;
                        continue;
                    }
                    if (TryReadOriginalPlainCache(reader, out DynamicSpillCacheSnapshot? snapshot)) child.Cells.Add(key, snapshot!);
                }
                return true;
            } catch (Exception ex) when (ex is IOException || ex is InvalidOperationException
                || ex is XmlException || ex is NotSupportedException) {
                return false;
            } finally {
                buffer.Release();
            }
        }

        private static string? ReadSpillAttribute(OfficeXmlPullReader reader, string name) =>
            reader.TryGetAttribute(OfficeXmlNamespaces.None, name, out string value) ? value : null;

        private static bool OriginalDynamicAnchorMatches(OfficeXmlPullReader reader, FixedArrayOwner owner) {
            if (!uint.TryParse(ReadSpillAttribute(reader, "cm"), out uint metadata)
                || metadata != owner.Cell.CellMetaIndex || reader.IsEmptyElement) return false;
            string expectedRange = ExcelA1.CellReference(owner.Top, owner.Left) + ":"
                + ExcelA1.CellReference(owner.Bottom, owner.Right);
            int cellDepth = reader.Depth;
            while (reader.Read() && reader.Depth > cellDepth) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != cellDepth + 1
                    || !reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "f")) continue;
                return ReadSpillAttribute(reader, "t") == "array"
                    && string.Equals(ReadSpillAttribute(reader, "ref"), expectedRange, StringComparison.Ordinal)
                    && TryReadSpillText(reader, out string formula)
                    && string.Equals(formula, owner.Cell.FormulaText, StringComparison.Ordinal);
            }
            return false;
        }

        private static bool TryReadOriginalPlainCache(OfficeXmlPullReader reader, out DynamicSpillCacheSnapshot? snapshot) {
            snapshot = null;
            if (ReadSpillAttribute(reader, "cm") != null) return false;
            string? type = ReadSpillAttribute(reader, "t");
            ExcelCellValueType? parsedType = null;
            if (type != null) {
                if (!ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(type, out ExcelCellValueType valueType)
                    || valueType == ExcelCellValueType.InlineString) return false;
                parsedType = valueType;
            }
            uint? valueMetadata = null;
            if (ReadSpillAttribute(reader, "vm") is string vm) {
                if (!uint.TryParse(vm, out uint parsed)) return false;
                valueMetadata = parsed;
            }

            string? value = null;
            bool seenMarker = false;
            int cellDepth = reader.Depth;
            if (!reader.IsEmptyElement) {
                while (reader.Read() && reader.Depth > cellDepth) {
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != cellDepth + 1) continue;
                    if (value == null && !seenMarker && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "f")
                        && ReadSpillAttribute(reader, "ca") is "1" or "true"
                        && ReadSpillAttribute(reader, "t") is null or "normal"
                        && ReadSpillAttribute(reader, "ref") == null && ReadSpillAttribute(reader, "si") == null
                        && TryReadSpillText(reader, out string marker) && marker.Length == 0) {
                        seenMarker = true;
                        continue;
                    }
                    if (value != null || !reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "v")
                        || !TryReadSpillText(reader, out value)) return false;
                }
            }
            if (value == null && valueMetadata == null) return false;
            snapshot = new DynamicSpillCacheSnapshot { Type = parsedType, Value = value, ValueMetaIndex = valueMetadata };
            return true;
        }

        private static bool TryReadSpillText(OfficeXmlPullReader reader, out string text) {
            text = string.Empty;
            if (reader.IsEmptyElement) return true;
            int depth = reader.Depth;
            System.Text.StringBuilder? segments = null;
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) {
                    if (segments != null) text = segments.ToString();
                    return true;
                }
                if (reader.NodeKind == OfficeXmlNodeKind.StartElement) return false;
                if (reader.NodeKind != OfficeXmlNodeKind.Text) continue;
                if (text.Length == 0) text = reader.GetText();
                else (segments ??= new System.Text.StringBuilder(text)).Append(reader.GetText());
            }
            return false;
        }

        private static bool IsSpreadsheetMainNamespace(string namespaceUri) =>
            string.Equals(namespaceUri, SpreadsheetMainNamespace, StringComparison.Ordinal)
            || string.Equals(namespaceUri, StrictSpreadsheetMainNamespace, StringComparison.Ordinal);
    }
}
