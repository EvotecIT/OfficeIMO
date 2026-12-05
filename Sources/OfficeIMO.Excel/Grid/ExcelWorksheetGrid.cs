using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Owns the worksheet grid independently of workbook parts and their relationships.</summary>
    internal sealed class ExcelWorksheetGrid {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private readonly List<ExcelGridRow> _rows = new List<ExcelGridRow>(256);
        private bool _positionsDirty;
        private bool _ordered = true;

        internal ExcelWorksheetGrid(OfficeXmlNamespaces.Table namespaces) {
            OfficeXmlTree tree = OfficeXmlTree.Create(namespaces, Spreadsheet, "sheetData");
            Root = new OfficeXmlNode(tree, tree.Root);
            UsesCompactRows = true;
        }

        internal ExcelWorksheetGrid(OfficeXmlNode root, bool usesCompactRows = false, bool preserveSourceMarkup = false) {
            Root = root;
            UsesCompactRows = usesCompactRows;
            PreserveSourceMarkup = preserveSourceMarkup;
        }

        internal OfficeXmlNode Root { get; }

        internal OfficeXmlNode Metadata { get; set; }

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
            row.Attach(this, before?.Markup ?? ExcelGridMarkup.TerminalExtension(Root));
            _rows.Insert(index, row);
            _positionsDirty = true;
        }

        internal void InsertAfter(ExcelGridRow row, ExcelGridRow after) {
            int following = _rows.IndexOf(after) + 1;
            InsertBefore(row, following < _rows.Count ? _rows[following] : null);
        }

        internal void RemoveRow(ExcelGridRow row) {
            if (!_rows.Remove(row)) return;
            row.Markup.Remove();
            row.Grid = null;
            _positionsDirty = true;
        }

        internal void ClearRows() {
            foreach (ExcelGridRow row in _rows) {
                row.Markup.Remove();
                row.Grid = null;
            }
            _rows.Clear();
            _positionsDirty = true;
        }

        internal void RemoveTail(ExcelGridRow first) {
            int start = _rows.IndexOf(first);
            if (start < 0) return;
            for (int index = start; index < _rows.Count; index++) {
                ExcelGridRow row = _rows[index];
                row.Markup.Remove();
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
                if (row.Markup.Attribute("r") != null
                    && (row.Markup.UInt32Attribute("r") is not uint explicitIndex || explicitIndex > ExcelA1.MaxRows)) {
                    row.EffectiveIndex = 0;
                    _ordered = false;
                    continue;
                }
                row.EffectiveIndex = ExcelWorksheetCoordinates.GetRowIndex(row.Markup, ref previous);
                if (row.EffectiveIndex <= last) _ordered = false;
            }
            _positionsDirty = false;
        }
    }
}
