using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Chooses the compact cells a row promotes, with the state each promoted cell is handed with.</summary>
    internal delegate bool CompactCellSelector<TState>(in ExcelStoredCell cell, out TState state);

    /// <summary>
    /// A row owns its layout and a sorted array of compact value cells. Cells that need metadata, rich text or formula
    /// attributes have their own nodes in the same row markup and are merged with the compact cells on enumeration or
    /// save.
    /// </summary>
    /// <remarks>
    /// A compact cell may hold a plain authored formula (<see cref="ExcelStoredCell.HasFormula"/>). Code that looks for
    /// formulas reads markup, so every markup lookup (<see cref="MarkupCells"/>, <see cref="FindMarkupCell(int)"/>,
    /// <see cref="FindCompactCell"/>, <see cref="Cells"/>) first turns the stored formulas it would pass into markup.
    /// Only readers that handle stored formulas themselves use <see cref="MarkupCellsBesideStoredFormulas"/> and
    /// <see cref="FindStoredCell(int)"/>.
    /// </remarks>
    internal sealed class ExcelGridRow {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private ExcelStoredCell[] _compact = Array.Empty<ExcelStoredCell>();
        private List<ExcelGridCell>? _markupCells;
        // Counts changes to the markup cells and their references. It is odd while a read places a promoted cell, which
        // other readers can meet, so a search that overlaps one is repeated. _markupOrder holds the count the cells were last
        // checked at, shifted left, with the low bit set when they were in column order.
        private int _markupVersion;
        private int _markupOrder = -1;
        private int _storedFormulas;
        private OfficeXmlNode _markup;
        // The row number of a row that has no markup yet; zero once it has.
        private int _virtualIndex;

        internal ExcelGridRow(OfficeXmlNode markup) => _markup = markup;

        internal ExcelGridRow() => _markup = ExcelGridMarkup.CreateDetached("row", 8);

        /// <summary>
        /// A row for a grid to take, with only a row number. It stays without markup until its markup is read, and gets
        /// it straight in the grid's markup when that happens after a grid has taken it.
        /// </summary>
        internal ExcelGridRow(int rowIndex) {
            EffectiveIndex = rowIndex;
            _virtualIndex = rowIndex;
        }

        /// <summary>A row of <paramref name="grid"/> with only a row number, whose markup is made when it is first read.</summary>
        internal ExcelGridRow(ExcelWorksheetGrid grid, int rowIndex) : this(rowIndex) => Grid = grid;

        /// <summary>
        /// The row's markup. A row created without markup gets it here, placed in its grid's markup by row order.
        /// </summary>
        internal OfficeXmlNode Markup {
            get {
                if (Volatile.Read(ref _virtualIndex) != 0) {
                    if (Grid != null) Grid.MaterializeRow(this);
                    else {
                        _markup = ExcelGridMarkup.CreateDetached("row", 8);
                        _markup.SetUInt32Attribute("r", (uint)_virtualIndex);
                        _virtualIndex = 0;
                    }
                }
                return _markup;
            }
        }

        /// <summary>True while the row has no markup: it has a row number and nothing else.</summary>
        internal bool IsVirtual => Volatile.Read(ref _virtualIndex) != 0;

        /// <summary>Gives a row without markup its markup, inserted before <paramref name="before"/>, and returns the row's node.</summary>
        internal OfficeXmlNode MaterializeMarkup(OfficeXmlNode root, OfficeXmlNode before) {
            if (_virtualIndex == 0) return _markup;
            OfficeXmlNode node = root.InsertBefore(root.CreateElement(Spreadsheet, "row"), before);
            node.SetUInt32Attribute("r", (uint)_virtualIndex);
            _markup = node;
            // Published last: a reader that sees the row as having markup sees the whole node.
            Volatile.Write(ref _virtualIndex, 0);
            return node;
        }

        /// <summary>Takes the row's markup out of its grid's markup; a row without markup has none to take.</summary>
        internal void DetachMarkup() {
            if (_virtualIndex == 0) _markup.Remove();
        }

        /// <summary>Reads the row number as <see cref="ExcelWorksheetCoordinates.GetRowIndex"/> reads it from markup.</summary>
        internal int ResolveRowIndex(ref int previousRowIndex) =>
            _virtualIndex != 0
                ? previousRowIndex = _virtualIndex
                : ExcelWorksheetCoordinates.GetRowIndex(_markup, ref previousRowIndex);

        /// <summary>True when the row's markup carries an <c>r</c> attribute; a row without markup always has one.</summary>
        internal bool HasRowIndexAttribute => _virtualIndex != 0 || _markup.HasAttribute("r");

        // A detached row is no one else's to read.
        private ExcelWorksheetGrid.LazyMarkupScope EnterLazyMarkupChange() =>
            Grid?.EnterLazyMarkupChange() ?? default;

        internal ExcelWorksheetGrid? Grid { get; set; }

        internal int EffectiveIndex { get; set; }

        internal int CompactCount { get; private set; }

        /// <summary>The row's markup cells, after its stored formulas have become markup cells.</summary>
        internal ExcelGridCellList MarkupCells {
            get {
                if (_storedFormulas != 0) PromoteStoredFormulas();
                return new ExcelGridCellList(_markupCells);
            }
        }

        /// <summary>The row's markup cells, leaving stored formulas in the compact cells.</summary>
        internal ExcelGridCellList MarkupCellsBesideStoredFormulas => new ExcelGridCellList(_markupCells);

        internal bool HasStoredFormulas => _storedFormulas != 0;

        /// <summary>Whether the row holds anything but compact values.</summary>
        internal bool HasMarkupCellsOrFormulas => _markupCells is { Count: > 0 } || HasStoredFormulas;

        internal bool HasOrderedCells { get; set; } = true;

        internal uint? RowIndex {
            get => _virtualIndex != 0 ? (uint)_virtualIndex : ReadIndex("r");
            set {
                if (_virtualIndex != 0 && value is uint index && index is > 0U and <= (uint)int.MaxValue) {
                    _virtualIndex = (int)index;
                    EffectiveIndex = _virtualIndex;
                } else {
                    Markup.SetUInt32Attribute("r", value);
                }
                Grid?.InvalidateRowPositions();
            }
        }

        internal uint? StyleIndex {
            get => _virtualIndex == 0 && uint.TryParse(_markup.Attribute("s"), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out uint index) ? index : null;
            set => Markup.SetUInt32Attribute("s", value);
        }

        internal double? Height {
            get => _virtualIndex == 0 && _markup.Attribute("ht") is { Length: > 0 } height ? XmlConvert.ToDouble(height) : null;
            set => Markup.SetDoubleAttribute("ht", value);
        }

        internal bool? Hidden {
            get => ReadBoolean("hidden");
            set => Markup.SetBooleanAttribute("hidden", value);
        }

        internal bool? CustomHeight {
            get => ReadBoolean("customHeight");
            set => Markup.SetBooleanAttribute("customHeight", value);
        }

        internal bool? CustomFormat {
            get => ReadBoolean("customFormat");
            set => Markup.SetBooleanAttribute("customFormat", value);
        }

        internal bool? Collapsed {
            get => ReadBoolean("collapsed");
            set => Markup.SetBooleanAttribute("collapsed", value);
        }

        internal byte? OutlineLevel {
            get => _virtualIndex == 0 && _markup.Attribute("outlineLevel") is { Length: > 0 } outline ? XmlConvert.ToByte(outline) : null;
            set => Markup.SetUInt32Attribute("outlineLevel", value);
        }

        internal string? Spans {
            get => _virtualIndex == 0 ? _markup.Attribute("spans") : null;
            set => Markup.SetAttribute("spans", value);
        }

        internal ExcelGridRow Clone() {
            var result = new ExcelGridRow(Markup.Clone()) {
                EffectiveIndex = EffectiveIndex,
                HasOrderedCells = HasOrderedCells
            };
            if (CompactCount > 0) {
                var copy = new ExcelStoredCell[CompactCount];
                Array.Copy(_compact, copy, CompactCount);
                result.TakeCompactCells(copy, copy.Length, _storedFormulas);
            }
            int markup = 0;
            foreach (OfficeXmlNode node in result.Markup.Children(Spreadsheet, "c")) {
                result.AdoptMarkupCell(node).CompactBefore = _markupCells![markup++].CompactBefore;
            }
            return result;
        }

        internal void Remove() => Grid?.RemoveRow(this);

        internal void Attach(ExcelWorksheetGrid grid, OfficeXmlNode before) {
            OfficeXmlNode markup = Markup;
            OfficeXmlNode attached = grid.Root.InsertBefore(markup, before);
            if (attached != markup && _markupCells != null) {
                int index = 0;
                foreach (OfficeXmlNode node in attached.Children(Spreadsheet, "c")) {
                    _markupCells[index++].Markup = node;
                }
            }
            _markup = attached;
            Grid = grid;
        }

        internal void TakeCompactCells(ExcelStoredCell[] cells, int count, int storedFormulas = 0) {
            _compact = cells;
            CompactCount = count;
            _storedFormulas = storedFormulas;
        }

        internal void CopyCompactValuesFrom(ExcelGridRow source) {
            if (source.CompactCount == 0) return;
            var copy = new ExcelStoredCell[source.CompactCount];
            Array.Copy(source._compact, copy, copy.Length);
            TakeCompactCells(copy, copy.Length, source._storedFormulas);
        }

        /// <summary>
        /// A compact cell, which may be a stored formula. Callers replace a cell in place only with the same kind of
        /// cell; <see cref="SetCompactCell"/> replaces it with any cell.
        /// </summary>
        internal ref ExcelStoredCell CompactCellAt(int index) => ref _compact[index];

        internal void SetCompactCell(int index, in ExcelStoredCell cell) {
            if (_compact[index].HasFormula) _storedFormulas--;
            if (cell.HasFormula) _storedFormulas++;
            _compact[index] = cell;
        }

        /// <summary>
        /// Returns a compact value cell index, or the bitwise complement of its ordered insertion position. A stored
        /// formula in the column becomes a markup cell first, so the result is never a formula.
        /// </summary>
        internal int FindCompactCell(int column) {
            int index = FindStoredCell(column);
            if (index < 0 || !_compact[index].HasFormula) return index;
            using ExcelWorksheetGrid.LazyMarkupScope scope = EnterLazyMarkupChange();
            index = FindStoredCell(column);
            if (index < 0 || !_compact[index].HasFormula) return index;
            PromoteCompactCell(index, CurrentRowIndex);
            return ~index;
        }

        /// <summary>Returns a compact cell index, stored formulas included, or the complement of its insertion position.</summary>
        internal int FindStoredCell(int column) => FindStoredCell(_compact, CompactCount, column);

        /// <summary>
        /// Copies the compact cell in a column. Another reader can turn compact cells into markup meanwhile, which moves
        /// the cells after them, so an index is not safe to hold across a read; a copy that overlaps one is taken again.
        /// </summary>
        internal bool TryReadStoredCell(int column, out ExcelStoredCell cell) {
            int version = Volatile.Read(ref _markupVersion);
            if ((version & 1) == 0) {
                bool found = CopyStoredCell(column, out cell);
                Interlocked.MemoryBarrier();
                if (Volatile.Read(ref _markupVersion) == version) return found;
            }
            using ExcelWorksheetGrid.LazyMarkupScope scope = EnterLazyMarkupChange();
            return CopyStoredCell(column, out cell);
        }

        private bool CopyStoredCell(int column, out ExcelStoredCell cell) {
            // The array and its count change one after the other, so the count is held to the array that was read.
            ExcelStoredCell[] cells = Volatile.Read(ref _compact);
            int index = FindStoredCell(cells, Math.Min(CompactCount, cells.Length), column);
            cell = index >= 0 ? cells[index] : default;
            return index >= 0;
        }

        private static int FindStoredCell(ExcelStoredCell[] cells, int count, int column) {
            if (count > 0 && cells[count - 1].Column <= column) {
                return cells[count - 1].Column == column ? count - 1 : ~count;
            }

            int low = 0, high = count - 1;
            while (low <= high) {
                int middle = low + ((high - low) >> 1);
                int candidate = cells[middle].Column;
                if (candidate == column) return middle;
                if (candidate < column) low = middle + 1;
                else high = middle - 1;
            }
            return ~low;
        }

        /// <summary>
        /// Adds a stored cell after the last one of a row no grid has yet. A grid without compact rows turns the row's cells
        /// into markup when it takes the row, so cells added later would be missing from its markup.
        /// </summary>
        internal void AppendCompactCell(in ExcelStoredCell cell, int initialCapacity) =>
            InsertCompactCell(CompactCount, cell, initialCapacity);

        internal void InsertCompactCell(int index, in ExcelStoredCell cell, int initialCapacity) {
            if (CompactCount == _compact.Length) {
                Array.Resize(ref _compact, Math.Max(initialCapacity, _compact.Length * 2));
            }
            if (index < CompactCount) Array.Copy(_compact, index, _compact, index + 1, CompactCount - index);
            _compact[index] = cell;
            CompactCount++;
            if (cell.HasFormula) _storedFormulas++;
        }

        internal ExcelGridCell AddMarkupCell(OfficeXmlNode markup, ExcelGridCell? before = null) {
            OfficeXmlNode reference = before?.Markup ?? ExcelGridMarkup.TerminalExtension(Markup);
            var cell = new ExcelGridCell(Markup.InsertBefore(markup, reference)) { Row = this };
            List<ExcelGridCell> cells = _markupCells ??= new List<ExcelGridCell>();
            if (before == null) cells.Add(cell);
            else cells.Insert(cells.IndexOf(before), cell);
            MarkupCellsChanged();
            return cell;
        }

        internal ExcelGridCell AppendCell(string reference) {
            OfficeXmlNode markup = Markup.CreateElement(Spreadsheet, "c");
            markup.SetAttribute("r", reference);
            return AddMarkupCell(markup);
        }

        internal bool IsAfterLastCell(int column) {
            if (!HasOrderedCells || CompactCount > 0 && _compact[CompactCount - 1].Column >= column) return false;
            if (_markupCells is not { Count: > 0 }) return true;
            int last = ExcelA1.ParseColumnIndexFromCellReferenceFast(_markupCells[_markupCells.Count - 1].Reference);
            return last > 0 && last < column;
        }

        internal ExcelGridCell? FindMarkupCell(int column) {
            if (Volatile.Read(ref _storedFormulas) != 0) {
                int stored = FindStoredCell(column);
                if (stored >= 0 && _compact[stored].HasFormula) {
                    using ExcelWorksheetGrid.LazyMarkupScope scope = EnterLazyMarkupChange();
                    stored = FindStoredCell(column);
                    if (stored >= 0 && _compact[stored].HasFormula) return PromoteCompactCell(stored, CurrentRowIndex);
                }
            }
            return FindMarkupCell(column, following: false);
        }

        internal ExcelGridCell? FindFollowingMarkupCell(int column) => FindMarkupCell(column, following: true);

        private ExcelGridCell? FindMarkupCell(int column, bool following) {
            int version = Volatile.Read(ref _markupVersion);
            if ((version & 1) == 0) {
                ExcelGridCell? found = SearchMarkupCells(column, following);
                Interlocked.MemoryBarrier();
                if (Volatile.Read(ref _markupVersion) == version) return found;
            }
            using ExcelWorksheetGrid.LazyMarkupScope scope = EnterLazyMarkupChange();
            return SearchMarkupCells(column, following);
        }

        private ExcelGridCell? SearchMarkupCells(int column, bool following) {
            if (_markupCells == null) return null;
            if (MarkupCellsInColumnOrder() && TrySearchMarkupCells(column, following, out ExcelGridCell? found)) return found;
            int nextImplicit = 1;
            int visitedCompact = 0;
            // Indexed, as another reader can add a cell meanwhile; FindMarkupCell then repeats the search. A list that
            // grows holds no cell at the new place until it is filled, here and in the searches below.
            for (int index = 0; index < _markupCells.Count; index++) {
                if (_markupCells[index] is not { } cell) continue;
                if (!HasOrderedCells && cell.CompactBefore > visitedCompact) {
                    visitedCompact = Math.Min(cell.CompactBefore, CompactCount);
                    if (visitedCompact != 0) nextImplicit = _compact[visitedCompact - 1].Column + 1;
                }
                int current = ExcelWorksheetCoordinates.GetColumnIndex(cell.Reference, ref nextImplicit);
                if (following ? current > column : current == column) return cell;
            }
            return null;
        }

        /// <summary>Records a change to the markup cells or to one of their references.</summary>
        internal void MarkupCellsChanged() => Volatile.Write(ref _markupVersion, _markupVersion + 2);

        /// <summary>
        /// True when every markup cell has a column of its own and the cells are in column order, which a row read in
        /// order keeps unless cells are moved out of it. The answer is kept until the cells or their references change.
        /// </summary>
        private bool MarkupCellsInColumnOrder() {
            int checkedAt = (Volatile.Read(ref _markupVersion) & 0x3FFFFFFF) << 1;
            int order = Volatile.Read(ref _markupOrder);
            if ((order & ~1) == checkedAt) return (order & 1) != 0;

            List<ExcelGridCell> cells = _markupCells!;
            bool ordered = true;
            int previous = 0;
            for (int index = 0; index < cells.Count && ordered; index++) {
                int column = ExcelA1.ParseColumnIndexFromCellReferenceFast(cells[index]?.Reference);
                ordered = column > 0 && column >= previous;
                previous = column;
            }
            Volatile.Write(ref _markupOrder, checkedAt | (ordered ? 1 : 0));
            return ordered;
        }

        /// <summary>
        /// Finds what the walk in <see cref="FindMarkupCell(int, bool)"/> finds, by binary search over cells in column
        /// order, returning the first of cells that share a column as the walk does. Returns false when a cell it
        /// reads has no column of its own, as while another reader adds a cell.
        /// </summary>
        private bool TrySearchMarkupCells(int column, bool following, out ExcelGridCell? found) {
            List<ExcelGridCell> cells = _markupCells!;
            int low = 0, high = cells.Count, highColumn = 0;
            ExcelGridCell? highCell = null;
            while (low < high) {
                int middle = low + ((high - low) >> 1);
                ExcelGridCell cell = cells[middle];
                int candidate = ExcelA1.ParseColumnIndexFromCellReferenceFast(cell?.Reference);
                if (candidate <= 0) {
                    found = null;
                    return false;
                }
                if (candidate < column || (following && candidate == column)) {
                    low = middle + 1;
                } else {
                    high = middle;
                    highColumn = candidate;
                    highCell = cell;
                }
            }
            found = following || highColumn == column ? highCell : null;
            return true;
        }

        internal int CompactsBefore(ExcelGridCell cell) {
            if (!HasOrderedCells && cell.CompactBefore >= 0) return Math.Min(cell.CompactBefore, CompactCount);
            int column = ExcelA1.ParseColumnIndexFromCellReferenceFast(cell.Reference);
            int index = FindStoredCell(column);
            return index < 0 ? ~index : index;
        }

        internal ExcelGridCell AdoptMarkupCell(OfficeXmlNode node) {
            var cell = new ExcelGridCell(node) { Row = this };
            (_markupCells ??= new List<ExcelGridCell>()).Add(cell);
            MarkupCellsChanged();
            return cell;
        }

        internal void Append(ExcelGridCell cell) => InsertBefore(cell, null);

        internal void InsertBefore(ExcelGridCell cell, ExcelGridCell? before) {
            cell.Row?.RemoveMarkupCell(cell);
            OfficeXmlNode reference = before?.Markup ?? ExcelGridMarkup.TerminalExtension(Markup);
            List<ExcelGridCell> cells = _markupCells ??= new List<ExcelGridCell>();
            int position = before == null ? cells.Count : cells.IndexOf(before);
            cell.Markup = Markup.InsertBefore(cell.Markup, reference);
            cell.Row = this;
            cells.Insert(position, cell);
            MarkupCellsChanged();
        }

        internal void InsertAfter(ExcelGridCell cell, ExcelGridCell after) {
            int following = _markupCells!.IndexOf(after) + 1;
            InsertBefore(cell, following < _markupCells.Count ? _markupCells[following] : null);
        }

        internal ExcelGridCell? PreviousMarkupCell(ExcelGridCell cell) {
            int index = _markupCells?.IndexOf(cell) ?? -1;
            return index > 0 ? _markupCells![index - 1] : null;
        }

        /// <summary>Returns editable handles, promoting compact values when a caller needs the full cell.</summary>
        internal IReadOnlyList<ExcelGridCell> Cells() {
            if (CompactCount == 0) return _markupCells ?? (IReadOnlyList<ExcelGridCell>)Array.Empty<ExcelGridCell>();

            using ExcelWorksheetGrid.LazyMarkupScope scope = EnterLazyMarkupChange();
            if (CompactCount == 0) return _markupCells ?? (IReadOnlyList<ExcelGridCell>)Array.Empty<ExcelGridCell>();
            // Odd until the compact cells have moved, so a lookup meanwhile waits for the scope instead of missing one.
            Volatile.Write(ref _markupVersion, _markupVersion + 1);
            Interlocked.MemoryBarrier();
            int rowIndex = CurrentRowIndex;
            ExcelGridCellList markupCells = MarkupCellsBesideStoredFormulas;
            var cells = new List<ExcelGridCell>(CompactCount + markupCells.Count);
            int index = 0;
            foreach (ExcelGridCell cell in markupCells) {
                int preceding = CompactsBefore(cell);
                while (index < preceding) {
                    cells.Add(InsertCompactMarkup(_compact[index++], rowIndex, cell.Markup));
                }
                cell.CompactBefore = -1;
                cells.Add(cell);
            }
            OfficeXmlNode terminal = ExcelGridMarkup.TerminalExtension(Markup);
            while (index < CompactCount) {
                cells.Add(InsertCompactMarkup(_compact[index++], rowIndex, terminal));
            }
            // The markup cells come first: a reader that sees no compact cells sees the markup cells they became.
            Volatile.Write(ref _markupCells, cells);
            Interlocked.MemoryBarrier();
            ClearCompactCells();
            Volatile.Write(ref _markupVersion, _markupVersion + 1);
            return cells;
        }

        internal void ClearCompactCells() => TakeCompactCells(Array.Empty<ExcelStoredCell>(), 0);

        internal int CurrentRowIndex => RowIndex is uint explicitIndex ? checked((int)explicitIndex) : EffectiveIndex;

        /// <summary>Turns the row's stored formulas into markup cells, in place.</summary>
        internal void PromoteStoredFormulas() {
            if (Volatile.Read(ref _storedFormulas) == 0) return;
            using ExcelWorksheetGrid.LazyMarkupScope scope = EnterLazyMarkupChange();
            if (_storedFormulas == 0) return;
            int rowIndex = CurrentRowIndex;
            for (int index = CompactCount - 1; index >= 0 && _storedFormulas != 0; index--) {
                if (_compact[index].HasFormula) PromoteCompactCell(index, rowIndex);
            }
        }

        internal bool ShiftCompactColumns(int firstColumn, int count, bool deleting) {
            // A structural edit rewrites formulas in markup.
            PromoteStoredFormulas();
            int limit = checked(firstColumn + count);
            int insertion = 0;
            int firstDeleted = -1;
            int deleted = 0;
            bool changed = false;
            for (int index = 0; index < CompactCount; index++) {
                ExcelStoredCell cell = _compact[index];
                if (cell.Column >= firstColumn) {
                    changed = true;
                    if (deleting && cell.Column < limit) {
                        if (firstDeleted < 0) firstDeleted = index;
                        deleted++;
                        continue;
                    }
                    cell.Column = checked(cell.Column + (deleting ? -count : count));
                }
                _compact[insertion++] = cell;
            }
            Array.Clear(_compact, insertion, CompactCount - insertion);
            CompactCount = insertion;
            if (!HasOrderedCells && deleted > 0) {
                foreach (ExcelGridCell markup in MarkupCellsBesideStoredFormulas) {
                    if (markup.CompactBefore > firstDeleted) {
                        markup.CompactBefore -= Math.Min(markup.CompactBefore - firstDeleted, deleted);
                    }
                }
            }
            return changed;
        }

        internal void RemoveMarkupCell(ExcelGridCell cell) {
            if (_markupCells == null || !_markupCells.Remove(cell)) return;
            MarkupCellsChanged();
            cell.Markup.Remove();
            cell.Row = null;
        }

        internal ExcelGridCell PromoteCompactCell(int index, int rowIndex) {
            ExcelStoredCell value = _compact[index];
            ExcelGridCell? before = null;
            foreach (ExcelGridCell item in MarkupCellsBesideStoredFormulas) {
                if (CompactsBefore(item) > index) {
                    before = item;
                    break;
                }
            }
            ExcelGridCell attached = InsertCompactMarkup(value, rowIndex, before?.Markup ?? ExcelGridMarkup.TerminalExtension(Markup));
            List<ExcelGridCell> cells = _markupCells ??= new List<ExcelGridCell>();
            Volatile.Write(ref _markupVersion, _markupVersion + 1);
            Interlocked.MemoryBarrier();
            cells.Insert(before == null ? cells.Count : cells.IndexOf(before), attached);
            if (!HasOrderedCells) {
                attached.CompactBefore = index;
                foreach (ExcelGridCell item in cells) {
                    if (item.CompactBefore > index) item.CompactBefore--;
                }
            }
            CompactCount--;
            if (index < CompactCount) Array.Copy(_compact, index + 1, _compact, index, CompactCount - index);
            _compact[CompactCount] = default;
            // Published last: a reader that sees no stored formulas sees the markup cells they became.
            if (value.HasFormula) Volatile.Write(ref _storedFormulas, _storedFormulas - 1);
            Volatile.Write(ref _markupVersion, _markupVersion + 1);
            return attached;
        }

        /// <summary>
        /// Promotes every compact cell <paramref name="select"/> accepts, in one pass over the row, and hands
        /// each new cell to <paramref name="promoted"/> as it is placed. The result matches promoting the cells one at a
        /// time with <see cref="PromoteCompactCell"/>: markup order, positions in the row markup and the compact cells
        /// left behind are the same.
        /// </summary>
        internal void PromoteCompactCells<TState>(int rowIndex, CompactCellSelector<TState> select, Action<ExcelGridCell, TState> promoted) {
            int count = CompactCount;
            bool[]? selected = null;
            TState[]? states = null;
            int selectedCount = 0;
            for (int index = 0; index < count; index++) {
                if (!select(in _compact[index], out TState state)) continue;
                selected ??= new bool[count];
                states ??= new TState[count];
                selected[index] = true;
                states[index] = state;
                selectedCount++;
            }
            if (selected == null) return;

            List<ExcelGridCell>? existing = _markupCells;
            int existingCount = existing?.Count ?? 0;
            // Where each existing cell sits among the compact cells before any of them moves.
            var compactsBefore = new int[existingCount];
            for (int index = 0; index < existingCount; index++) compactsBefore[index] = CompactsBefore(existing![index]);

            var cells = new List<ExcelGridCell>(existingCount + selectedCount);
            int compact = 0, kept = 0;
            for (int index = 0; index < existingCount; index++) {
                ExcelGridCell cell = existing![index];
                for (; compact < compactsBefore[index]; compact++) {
                    Place(compact, cell.Markup);
                }
                cells.Add(cell);
            }
            OfficeXmlNode terminal = ExcelGridMarkup.TerminalExtension(Markup);
            for (; compact < count; compact++) Place(compact, terminal);

            if (!HasOrderedCells && existingCount > 0) {
                // An existing cell's compact position drops by the promoted cells that stood before it.
                var promotedBefore = new int[count + 1];
                for (int index = 0; index < count; index++) promotedBefore[index + 1] = promotedBefore[index] + (selected[index] ? 1 : 0);
                for (int index = 0; index < existingCount; index++) {
                    ExcelGridCell cell = existing![index];
                    if (cell.CompactBefore > 0) cell.CompactBefore -= promotedBefore[Math.Min(cell.CompactBefore, count)];
                }
            }

            Array.Clear(_compact, kept, count - kept);
            CompactCount = kept;
            _markupCells = cells;
            MarkupCellsChanged();

            void Place(int index, OfficeXmlNode before) {
                if (!selected[index]) {
                    _compact[kept++] = _compact[index];
                    return;
                }
                ExcelGridCell attached = InsertCompactMarkup(_compact[index], rowIndex, before);
                if (!HasOrderedCells) attached.CompactBefore = kept;
                cells.Add(attached);
                promoted(attached, states![index]);
            }
        }

        private ExcelGridCell InsertCompactMarkup(in ExcelStoredCell value, int rowIndex, OfficeXmlNode before) {
            OfficeXmlNode node = Markup.InsertBefore(Markup.CreateElement(Spreadsheet, "c"), before);
            var cell = new ExcelGridCell(node) { Row = this };
            WriteStoredCell(value, rowIndex, cell);
            return cell;
        }

        /// <summary>A detached markup cell with what a compact cell holds, which leaves the compact cell in its row.</summary>
        internal static ExcelGridCell CopyToMarkup(in ExcelStoredCell value, int rowIndex) {
            var cell = new ExcelGridCell();
            WriteStoredCell(value, rowIndex, cell);
            return cell;
        }

        private static void WriteStoredCell(in ExcelStoredCell value, int rowIndex, ExcelGridCell cell) {
            OfficeXmlNode node = cell.Markup;
            cell.Reference = ExcelA1.CellReference(rowIndex, value.Column);
            if (value.HasStyle) cell.StyleIndex = value.Style;
            if (value.HasFormula) {
                // As an authored formula is built: the f element in the cell's own markup, then its text.
                node.Append(node.CreateElement(Spreadsheet, "f")).SetInnerText(value.FormulaText!);
                return;
            }
            if (value.Type != ExcelStoredCellType.Absent) node.SetAttribute("t", ExcelStoredCell.TypeName(value.Type));
            if (value.Type == ExcelStoredCellType.InlineString) {
                OfficeXmlNode inline = node.Append(node.CreateElement(Spreadsheet, "is"));
                OfficeXmlNode text = inline.Append(inline.CreateElement(Spreadsheet, "t"));
                if (value.PreservesSpace) text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                if (value.Value is { Length: > 0 } content) text.SetInnerText(content);
                return;
            }
            if (value.HasValue) cell.ValueText = value.Value;
        }

        private uint? ReadIndex(string name) =>
            _virtualIndex == 0 && _markup.Attribute(name) is { Length: > 0 } value ? XmlConvert.ToUInt32(value) : null;

        private bool? ReadBoolean(string name) =>
            _virtualIndex == 0 && _markup.Attribute(name) is { Length: > 0 } value ? XmlConvert.ToBoolean(value) : null;
    }

    /// <summary>
    /// A row's markup cells. Enumerating it uses the list's own enumerator, so walking every row of a large grid
    /// allocates nothing.
    /// </summary>
    internal readonly struct ExcelGridCellList : IReadOnlyList<ExcelGridCell> {
        private static readonly List<ExcelGridCell> None = new List<ExcelGridCell>(0);
        private readonly List<ExcelGridCell>? _cells;

        internal ExcelGridCellList(List<ExcelGridCell>? cells) => _cells = cells;

        public int Count => _cells?.Count ?? 0;

        public ExcelGridCell this[int index] => (_cells ?? None)[index];

        public List<ExcelGridCell>.Enumerator GetEnumerator() => (_cells ?? None).GetEnumerator();

        /// <summary>Copies the cells into a list the caller may change while it walks them.</summary>
        internal List<ExcelGridCell> ToList() => _cells == null ? new List<ExcelGridCell>(0) : new List<ExcelGridCell>(_cells);

        IEnumerator<ExcelGridCell> IEnumerable<ExcelGridCell>.GetEnumerator() => GetEnumerator();

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
