using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A row owns its layout and a sorted array of compact value cells. Cells that need formulas, metadata or rich
    /// text have their own nodes in the same row markup and are merged with the compact cells on enumeration or save.
    /// </summary>
    internal sealed class ExcelGridRow {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private ExcelStoredCell[] _compact = Array.Empty<ExcelStoredCell>();
        private List<ExcelGridCell>? _markupCells;

        internal ExcelGridRow(OfficeXmlNode markup) => Markup = markup;

        internal ExcelGridRow() {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, "row", 8);
            Markup = new OfficeXmlNode(tree, tree.Root);
        }

        internal OfficeXmlNode Markup { get; private set; }

        internal ExcelWorksheetGrid? Grid { get; set; }

        internal int EffectiveIndex { get; set; }

        internal int CompactCount { get; private set; }

        internal ExcelGridCellList MarkupCells => new ExcelGridCellList(_markupCells);

        internal bool HasOrderedCells { get; set; } = true;

        internal uint? RowIndex {
            get => ReadIndex("r");
            set {
                Markup.SetUInt32Attribute("r", value);
                Grid?.InvalidateRowPositions();
            }
        }

        internal uint? StyleIndex {
            get => uint.TryParse(Markup.Attribute("s"), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out uint index) ? index : null;
            set => Markup.SetUInt32Attribute("s", value);
        }

        internal double? Height {
            get => Markup.Attribute("ht") is { Length: > 0 } height ? XmlConvert.ToDouble(height) : null;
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
            get => Markup.Attribute("outlineLevel") is { Length: > 0 } outline ? XmlConvert.ToByte(outline) : null;
            set => Markup.SetUInt32Attribute("outlineLevel", value);
        }

        internal string? Spans {
            get => Markup.Attribute("spans");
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
                result.TakeCompactCells(copy, copy.Length);
            }
            int markup = 0;
            foreach (OfficeXmlNode node in result.Markup.Children(Spreadsheet, "c")) {
                result.AdoptMarkupCell(node).CompactBefore = MarkupCells[markup++].CompactBefore;
            }
            return result;
        }

        internal void Remove() => Grid?.RemoveRow(this);

        internal void Attach(ExcelWorksheetGrid grid, OfficeXmlNode before) {
            OfficeXmlNode attached = grid.Root.InsertBefore(Markup, before);
            if (attached != Markup && _markupCells != null) {
                int index = 0;
                foreach (OfficeXmlNode node in attached.Children(Spreadsheet, "c")) {
                    _markupCells[index++].Markup = node;
                }
            }
            Markup = attached;
            Grid = grid;
        }

        internal void TakeCompactCells(ExcelStoredCell[] cells, int count) {
            _compact = cells;
            CompactCount = count;
        }

        internal void CopyCompactValuesFrom(ExcelGridRow source) {
            if (source.CompactCount == 0) return;
            var copy = new ExcelStoredCell[source.CompactCount];
            Array.Copy(source._compact, copy, copy.Length);
            TakeCompactCells(copy, copy.Length);
        }

        internal ref ExcelStoredCell CompactCellAt(int index) => ref _compact[index];

        /// <summary>Returns a compact cell index, or the bitwise complement of its ordered insertion position.</summary>
        internal int FindCompactCell(int column) {
            int count = CompactCount;
            if (count > 0 && _compact[count - 1].Column <= column) {
                return _compact[count - 1].Column == column ? count - 1 : ~count;
            }

            int low = 0, high = count - 1;
            while (low <= high) {
                int middle = low + ((high - low) >> 1);
                int candidate = _compact[middle].Column;
                if (candidate == column) return middle;
                if (candidate < column) low = middle + 1;
                else high = middle - 1;
            }
            return ~low;
        }

        internal void InsertCompactCell(int index, in ExcelStoredCell cell, int initialCapacity) {
            if (CompactCount == _compact.Length) {
                Array.Resize(ref _compact, Math.Max(initialCapacity, _compact.Length * 2));
            }
            if (index < CompactCount) Array.Copy(_compact, index, _compact, index + 1, CompactCount - index);
            _compact[index] = cell;
            CompactCount++;
        }

        internal ExcelGridCell AddMarkupCell(OfficeXmlNode markup, ExcelGridCell? before = null) {
            OfficeXmlNode reference = before?.Markup ?? ExcelGridMarkup.TerminalExtension(Markup);
            var cell = new ExcelGridCell(Markup.InsertBefore(markup, reference)) { Row = this };
            List<ExcelGridCell> cells = _markupCells ??= new List<ExcelGridCell>();
            if (before == null) cells.Add(cell);
            else cells.Insert(cells.IndexOf(before), cell);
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
            return FindMarkupCell(column, following: false);
        }

        internal ExcelGridCell? FindFollowingMarkupCell(int column) => FindMarkupCell(column, following: true);

        private ExcelGridCell? FindMarkupCell(int column, bool following) {
            if (_markupCells == null) return null;
            int nextImplicit = 1;
            int visitedCompact = 0;
            foreach (ExcelGridCell cell in _markupCells) {
                if (!HasOrderedCells && cell.CompactBefore > visitedCompact) {
                    visitedCompact = Math.Min(cell.CompactBefore, CompactCount);
                    if (visitedCompact != 0) nextImplicit = _compact[visitedCompact - 1].Column + 1;
                }
                int current = ExcelWorksheetCoordinates.GetColumnIndex(cell.Reference, ref nextImplicit);
                if (following ? current > column : current == column) return cell;
            }
            return null;
        }

        internal int CompactsBefore(ExcelGridCell cell) {
            if (!HasOrderedCells && cell.CompactBefore >= 0) return Math.Min(cell.CompactBefore, CompactCount);
            int column = ExcelA1.ParseColumnIndexFromCellReferenceFast(cell.Reference);
            int index = FindCompactCell(column);
            return index < 0 ? ~index : index;
        }

        internal ExcelGridCell AdoptMarkupCell(OfficeXmlNode node) {
            var cell = new ExcelGridCell(node) { Row = this };
            (_markupCells ??= new List<ExcelGridCell>()).Add(cell);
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

            int rowIndex = RowIndex is uint explicitIndex ? checked((int)explicitIndex) : EffectiveIndex;
            ExcelGridCellList markupCells = MarkupCells;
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
            ClearCompactCells();
            _markupCells = cells;
            return _markupCells;
        }

        internal void ClearCompactCells() => TakeCompactCells(Array.Empty<ExcelStoredCell>(), 0);

        internal bool ShiftCompactColumns(int firstColumn, int count, bool deleting) {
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
                foreach (ExcelGridCell markup in MarkupCells) {
                    if (markup.CompactBefore > firstDeleted) {
                        markup.CompactBefore -= Math.Min(markup.CompactBefore - firstDeleted, deleted);
                    }
                }
            }
            return changed;
        }

        internal void RemoveMarkupCell(ExcelGridCell cell) {
            if (_markupCells == null || !_markupCells.Remove(cell)) return;
            cell.Markup.Remove();
            cell.Row = null;
        }

        internal ExcelGridCell PromoteCompactCell(int index, int rowIndex) {
            ExcelStoredCell value = _compact[index];
            ExcelGridCell? before = null;
            foreach (ExcelGridCell item in MarkupCells) {
                if (CompactsBefore(item) > index) {
                    before = item;
                    break;
                }
            }
            ExcelGridCell attached = InsertCompactMarkup(value, rowIndex, before?.Markup ?? ExcelGridMarkup.TerminalExtension(Markup));
            List<ExcelGridCell> cells = _markupCells ??= new List<ExcelGridCell>();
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
            return attached;
        }

        private ExcelGridCell InsertCompactMarkup(in ExcelStoredCell value, int rowIndex, OfficeXmlNode before) {
            OfficeXmlNode node = Markup.InsertBefore(Markup.CreateElement(Spreadsheet, "c"), before);
            var cell = new ExcelGridCell(node) { Row = this, Reference = ExcelA1.CellReference(rowIndex, value.Column) };
            if (value.HasStyle) cell.StyleIndex = value.Style;
            if (value.Type != ExcelStoredCellType.Absent) node.SetAttribute("t", ExcelStoredCell.TypeName(value.Type));
            if (value.HasValue) cell.ValueText = value.Value;
            return cell;
        }

        private uint? ReadIndex(string name) =>
            Markup.Attribute(name) is { Length: > 0 } value ? XmlConvert.ToUInt32(value) : null;

        private bool? ReadBoolean(string name) =>
            Markup.Attribute(name) is { Length: > 0 } value ? XmlConvert.ToBoolean(value) : null;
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
