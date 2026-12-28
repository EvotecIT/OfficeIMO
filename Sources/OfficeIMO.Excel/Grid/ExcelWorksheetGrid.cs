using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Owns the worksheet grid independently of workbook parts and their relationships.</summary>
    internal sealed class ExcelWorksheetGrid {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private readonly List<ExcelGridRow> _rows = new List<ExcelGridRow>(256);
        private bool _positionsDirty;
        private bool _ordered = true;
        private readonly OfficeXmlNode _root;
        // Rows created without markup (see GetOrCreateRow) and not yet given it.
        private int _virtualRows;
        // Set once the grid's rows have needed markup; rows created after that get markup straight away.
        private bool _rowsNeedMarkup;
        private readonly object _lazyMarkupGate = new object();

        internal ExcelWorksheetGrid(OfficeXmlNamespaces.Table namespaces) {
            OfficeXmlTree tree = OfficeXmlTree.Create(namespaces, Spreadsheet, "sheetData");
            _root = new OfficeXmlNode(tree, tree.Root);
            UsesCompactRows = true;
        }

        internal ExcelWorksheetGrid(OfficeXmlNode root, bool usesCompactRows = false, bool preserveSourceMarkup = false) {
            _root = root;
            UsesCompactRows = usesCompactRows;
            PreserveSourceMarkup = preserveSourceMarkup;
        }

        /// <summary>The <c>sheetData</c> markup, after every row created without markup has been given it.</summary>
        internal OfficeXmlNode Root {
            get {
                if (Volatile.Read(ref _virtualRows) != 0) MaterializeRows();
                return _root;
            }
        }

        /// <summary>
        /// The <c>sheetData</c> markup without making markup for rows that have none (<see cref="ExcelGridRow.IsVirtual"/>).
        /// Its row children are the rows with markup; readers that use it account for <see cref="VirtualRowCount"/>.
        /// </summary>
        internal OfficeXmlNode RootBesideVirtualRows => _root;

        /// <summary>The number of rows that have no markup yet.</summary>
        internal int VirtualRowCount => Volatile.Read(ref _virtualRows);

        /// <summary>The workbook lock that cell writes take; lazy markup changes take it too.</summary>
        internal ReaderWriterLockSlim? DocumentLock { get; set; }

        /// <summary>Enters the workbook read lock for a read of the whole grid, such as writing it out for a reader.</summary>
        internal Locking.ReadScope EnterRead() => DocumentLock is { } documentLock ? Locking.EnterRead(documentLock) : default;

        /// <summary>
        /// Enters the scope for a markup change a read can trigger: a row created without markup getting it, or a stored
        /// formula becoming a markup cell. Reads share the workbook read lock, which keeps writers out, so under it the grid's
        /// gate keeps two such changes apart; a caller holding no lock takes the write lock first, as cell writes do, and
        /// one holding the write lock (or opted out of locking) takes only the gate. Callers check again inside the scope.
        /// </summary>
        internal LazyMarkupScope EnterLazyMarkupChange() {
            ReaderWriterLockSlim? taken = null;
            ReaderWriterLockSlim? documentLock = DocumentLock;
            if (documentLock != null && !Locking.IsNoLock && !documentLock.IsWriteLockHeld && !documentLock.IsReadLockHeld) {
                documentLock.EnterWriteLock();
                taken = documentLock;
            }
            Monitor.Enter(_lazyMarkupGate);
            return new LazyMarkupScope(taken, _lazyMarkupGate);
        }

        internal readonly struct LazyMarkupScope : IDisposable {
            private readonly ReaderWriterLockSlim? _writeLock;
            private readonly object? _gate;

            internal LazyMarkupScope(ReaderWriterLockSlim? writeLock, object gate) {
                _writeLock = writeLock;
                _gate = gate;
            }

            public void Dispose() {
                if (_gate != null) Monitor.Exit(_gate);
                _writeLock?.ExitWriteLock();
            }
        }

        /// <summary>
        /// Gives every row created without markup its markup, in row order, and from then on creates rows with markup:
        /// code that has reached for the markup once is likely to again, and each pass walks every row.
        /// </summary>
        internal void MaterializeRows() {
            using LazyMarkupScope scope = EnterLazyMarkupChange();
            _rowsNeedMarkup = true;
            if (_virtualRows == 0) return;
            OfficeXmlNode next = ExcelGridMarkup.TerminalExtension(_root);
            for (int index = _rows.Count - 1; index >= 0; index--) {
                next = _rows[index].MaterializeMarkup(_root, next);
            }
            // Published last: a reader that sees no rows without markup sees all of their markup.
            Volatile.Write(ref _virtualRows, 0);
        }

        /// <summary>
        /// Gives one row created without markup its markup, before the next row that has some. A row far from any such
        /// row gives every row its markup instead, so finding the place never walks the grid row by row.
        /// </summary>
        internal void MaterializeRow(ExcelGridRow row) {
            using LazyMarkupScope scope = EnterLazyMarkupChange();
            if (!row.IsVirtual) return;
            int position = IndexOfRow(row);
            if (position < 0) {
                MaterializeRows();
                return;
            }
            OfficeXmlNode before = ExcelGridMarkup.TerminalExtension(_root);
            for (int next = position + 1; next < _rows.Count; next++) {
                ExcelGridRow following = _rows[next];
                if (!following.IsVirtual) {
                    before = following.Markup;
                    break;
                }
                if (next - position == 64) {
                    MaterializeRows();
                    return;
                }
            }
            row.MaterializeMarkup(_root, before);
            Volatile.Write(ref _virtualRows, _virtualRows - 1);
        }

        private int IndexOfRow(ExcelGridRow row) {
            EnsureRowPositions();
            if (_ordered) {
                int position = FindPosition(row.EffectiveIndex);
                if (position >= 0 && _rows[position] == row) return position;
            }
            return _rows.IndexOf(row);
        }

        internal OfficeXmlNode Metadata { get; set; }

        // The column definitions of the metadata as of one version of its tree: new cells ask for their column's style.
        // Readers share the workbook read lock, so they exchange one reference.
        private ColumnStyles? _columnStyles;

        private sealed class ColumnStyles(OfficeXmlNode metadata, int version, List<(uint First, uint Last, uint Style)> columns) {
            internal OfficeXmlNode Metadata { get; } = metadata;
            internal int Version { get; } = version;
            internal List<(uint First, uint Last, uint Style)> Columns { get; } = columns;
        }

        /// <summary>The style the worksheet's column definitions give a cell of the column; zero without one.</summary>
        internal uint ColumnStyle(int column) {
            if (Metadata.IsNone) return 0U;
            ColumnStyles? known = _columnStyles;
            if (known == null || known.Version != Metadata.Tree!.Version || !known.Metadata.Equals(Metadata)) {
                known = new ColumnStyles(Metadata, Metadata.Tree!.Version, ReadColumnStyles(Metadata));
                _columnStyles = known;
            }

            foreach ((uint first, uint last, uint style) in known.Columns) {
                if (first <= (uint)column && (uint)column <= last) return style;
            }
            return 0U;
        }

        private static List<(uint First, uint Last, uint Style)> ReadColumnStyles(OfficeXmlNode metadata) {
            var result = new List<(uint First, uint Last, uint Style)>();
            OfficeXmlNode sheetData = metadata.Child(Spreadsheet, "sheetData");
            for (OfficeXmlNode columns = sheetData.Exists ? sheetData.PreviousSibling : metadata.LastChild;
                    columns.Exists; columns = columns.PreviousSibling) {
                if (!columns.Is(Spreadsheet, "cols")) continue;
                foreach (OfficeXmlNode definition in columns.Children(Spreadsheet, "col")) {
                    if (definition.UInt32Attribute("min") is uint first && definition.UInt32Attribute("max") is uint last) {
                        result.Add((first, last, definition.UInt32Attribute("style") ?? 0U));
                    }
                }
            }
            return result;
        }

        internal bool UsesCompactRows { get; }

        internal bool PreserveSourceMarkup { get; }

        internal IReadOnlyList<ExcelGridRow> Rows => _rows;

        internal ExcelWorksheetGrid Clone() {
            var copy = new ExcelWorksheetGrid(Root.Clone(), UsesCompactRows, PreserveSourceMarkup);
            int index = 0;
            foreach (OfficeXmlNode node in copy.Root.Children(Spreadsheet, "row")) {
                ExcelGridRow source = _rows[index++];
                ExcelGridRow row = copy.AdoptRow(node);
                row.HasOrderedCells = source.HasOrderedCells;
                row.CopyCompactValuesFrom(source);
                int markup = 0;
                foreach (OfficeXmlNode cell in node.Children(Spreadsheet, "c")) {
                    row.AdoptMarkupCell(cell).CompactBefore = source.MarkupCellsBesideStoredFormulas[markup++].CompactBefore;
                }
            }
            return copy;
        }

        internal ExcelGridRow AppendRow() =>
            AdoptRow(Root.InsertBefore(Root.CreateElement(Spreadsheet, "row"), ExcelGridMarkup.TerminalExtension(Root)));

        internal void Append(ExcelGridRow row) => InsertBefore(row, null);

        internal void InsertBefore(ExcelGridRow row, ExcelGridRow? before) {
            row.Remove();
            int index = before == null ? _rows.Count : _rows.IndexOf(before);
            // A row that follows every other one leaves their positions as they are.
            bool keepsPositions = !_positionsDirty && _ordered && index == _rows.Count && row.IsVirtual
                && (index == 0 || _rows[index - 1].EffectiveIndex < row.EffectiveIndex);
            if (row.IsVirtual && UsesCompactRows && !_rowsNeedMarkup) {
                row.Grid = this;
                _virtualRows++;
            } else {
                OfficeXmlNode reference = before?.Markup ?? ExcelGridMarkup.TerminalExtension(Root);
                if (row.IsVirtual) {
                    row.MaterializeMarkup(_root, reference);
                    row.Grid = this;
                } else {
                    row.Attach(this, reference);
                }
                if (!UsesCompactRows && row.CompactCount != 0) row.Cells();
            }
            _rows.Insert(index, row);
            if (!keepsPositions) _positionsDirty = true;
        }

        internal void InsertAfter(ExcelGridRow row, ExcelGridRow after) {
            int following = _rows.IndexOf(after) + 1;
            InsertBefore(row, following < _rows.Count ? _rows[following] : null);
        }

        internal void RemoveRow(ExcelGridRow row) {
            if (!_rows.Remove(row)) return;
            if (row.IsVirtual) _virtualRows--;
            row.DetachMarkup();
            row.Grid = null;
            _positionsDirty = true;
        }

        internal void ClearRows() {
            foreach (ExcelGridRow row in _rows) {
                row.DetachMarkup();
                row.Grid = null;
            }
            _rows.Clear();
            _virtualRows = 0;
            _positionsDirty = true;
        }

        internal void RemoveTail(ExcelGridRow first) {
            int start = _rows.IndexOf(first);
            if (start < 0) return;
            for (int index = start; index < _rows.Count; index++) {
                ExcelGridRow row = _rows[index];
                if (row.IsVirtual) _virtualRows--;
                row.DetachMarkup();
                row.Grid = null;
            }
            _rows.RemoveRange(start, _rows.Count - start);
            _positionsDirty = true;
        }

        internal ExcelGridRow AdoptRow(OfficeXmlNode node) {
            var row = new ExcelGridRow(node) { Grid = this };
            _rows.Add(row);
            _positionsDirty = true;
            return row;
        }

        internal ExcelGridRow? FindRow(int rowIndex) {
            int index = FindPosition(rowIndex);
            return index < 0 ? null : _rows[index];
        }

        internal ExcelGridRow GetOrCreateRow(int rowIndex, out bool created) {
            int position = FindPosition(rowIndex);
            if (position >= 0) {
                created = false;
                return _rows[position];
            }

            position = ~position;
            created = true;
            if (UsesCompactRows && !_rowsNeedMarkup) {
                // A new row holds only its number until something needs its markup; stored cells need none.
                var virtualRow = new ExcelGridRow(this, rowIndex);
                _rows.Insert(position, virtualRow);
                _virtualRows++;
                return virtualRow;
            }

            OfficeXmlNode reference = position < _rows.Count ? _rows[position].Markup : ExcelGridMarkup.TerminalExtension(Root);
            OfficeXmlNode node = Root.InsertBefore(Root.CreateElement(Spreadsheet, "row"), reference);
            node.SetUInt32Attribute("r", (uint)rowIndex);
            var row = new ExcelGridRow(node) { Grid = this, EffectiveIndex = rowIndex };
            _rows.Insert(position, row);
            created = true;
            return row;
        }

        internal void InvalidateRowPositions() => _positionsDirty = true;

        internal void EnsureRowPositions() {
            if (_positionsDirty) RefreshPositions();
        }

        private int FindPosition(int rowIndex) {
            EnsureRowPositions();
            if (_rows.Count == 0) return ~0;
            if (!_ordered) {
                int insertion = _rows.Count;
                for (int index = 0; index < _rows.Count; index++) {
                    int current = _rows[index].EffectiveIndex;
                    if (current == rowIndex) return index;
                    if (current > rowIndex && insertion == _rows.Count) insertion = index;
                }
                return ~insertion;
            }

            int last = _rows.Count - 1;
            int lastRow = _rows[last].EffectiveIndex;
            if (lastRow <= rowIndex) return lastRow == rowIndex ? last : ~_rows.Count;
            int start = 0;
            while (start <= last) {
                int middle = start + ((last - start) >> 1);
                int current = _rows[middle].EffectiveIndex;
                if (current == rowIndex) return middle;
                if (current < rowIndex) start = middle + 1;
                else last = middle - 1;
            }
            return ~start;
        }

        private void RefreshPositions() {
            int previous = 0;
            _ordered = true;
            foreach (ExcelGridRow row in _rows) {
                int last = previous;
                if (row.IsVirtual) {
                    row.EffectiveIndex = row.ResolveRowIndex(ref previous);
                    if (row.EffectiveIndex <= last) _ordered = false;
                    continue;
                }
                if (row.Markup.Attribute("r") != null
                    && (row.Markup.UInt32Attribute("r") is not uint explicitIndex || explicitIndex > ExcelA1.MaxRows)) {
                    row.EffectiveIndex = 0;
                    _ordered = false;
                    continue;
                }
                row.EffectiveIndex = row.ResolveRowIndex(ref previous);
                if (row.EffectiveIndex <= last) _ordered = false;
            }
            _positionsDirty = false;
        }
    }
}
