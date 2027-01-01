namespace OfficeIMO.Excel {
    /// <summary>
    /// The look a table style gives the cells of one table: header, totals, bands, emphasized columns and lines. Excel keeps
    /// it with the table instead of in the cell formats, so output without tables resolves it cell by cell.
    /// </summary>
    internal sealed class ExcelTableVisual {
        private readonly int _firstRow;
        private readonly int _firstColumn;
        private readonly int _lastRow;
        private readonly int _lastColumn;
        private readonly bool _hasHeader;
        private readonly bool _hasTotals;
        private readonly bool _showFirstColumn;
        private readonly bool _showLastColumn;
        private readonly bool _showRowStripes;
        private readonly bool _showColumnStripes;
        private readonly ExcelBuiltInTableStylePalette? _palette;
        private readonly bool _rightToLeft;
        private readonly ExcelPivotTableVisual? _pivot;

        /// <summary>A pivot table, which its own style tells apart by group and level.</summary>
        internal ExcelTableVisual(int firstRow, int firstColumn, int lastRow, int lastColumn, ExcelPivotTableVisual pivot, bool rightToLeft = false)
            : this(firstRow, firstColumn, lastRow, lastColumn, true, false, false, false, false, false, null, rightToLeft) => _pivot = pivot;

        internal ExcelTableVisual(
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn,
            bool hasHeader,
            bool hasTotals,
            bool showFirstColumn,
            bool showLastColumn,
            bool showRowStripes,
            bool showColumnStripes,
            ExcelBuiltInTableStylePalette? palette,
            bool rightToLeft = false) {
            _firstRow = firstRow;
            _firstColumn = firstColumn;
            _lastRow = lastRow;
            _lastColumn = lastColumn;
            _hasHeader = hasHeader;
            _hasTotals = hasTotals;
            _showFirstColumn = showFirstColumn;
            _showLastColumn = showLastColumn;
            _showRowStripes = showRowStripes;
            _showColumnStripes = showColumnStripes;
            _palette = palette;
            _rightToLeft = rightToLeft;
        }

        internal bool CoversRow(int row) => row >= _firstRow && row <= _lastRow;

        // Addresses continue to identify logical table columns for banding and
        // emphasis. Only the derived outline's physical sides change direction.
        internal ExcelTableVisual WithRightToLeftLayout() => _pivot != null ? new(_firstRow, _firstColumn, _lastRow, _lastColumn, _pivot, rightToLeft: true) : new(
            _firstRow, _firstColumn, _lastRow, _lastColumn, _hasHeader, _hasTotals,
            _showFirstColumn, _showLastColumn, _showRowStripes, _showColumnStripes,
            _palette, rightToLeft: true);

        internal bool IsHeaderCell(int row, int column) =>
            _hasHeader && row == _firstRow && column >= _firstColumn && column <= _lastColumn;

        internal bool TryResolve(int row, int column, out ExcelTableCellVisual? visual) {
            visual = null;
            if (_palette == null && _pivot == null || row < _firstRow || row > _lastRow || column < _firstColumn || column > _lastColumn) {
                return false;
            }
            if (_pivot != null || _palette == null) {
                visual = _pivot?.Resolve(row, column);
                if (_rightToLeft && visual != null) visual = visual with { LeftEdge = visual.RightEdge, RightEdge = visual.LeftEdge };
                return visual != null;
            }

            bool header = _hasHeader && row == _firstRow;
            bool totals = _hasTotals && row == _lastRow;
            int bodyRow = row - _firstRow - (_hasHeader ? 1 : 0);
            int tableColumn = column - _firstColumn;
            string? fill = header ? _palette.HeaderFill : _palette.BodyFill;
            if (!header && !totals) {
                if (_showRowStripes && bodyRow >= 0 && bodyRow % 2 == 0) {
                    fill = _palette.StripeFill ?? fill;
                }
                if (_showColumnStripes && tableColumn % 2 == 0) {
                    fill = _palette.StripeFill ?? fill;
                }
            }

            bool emphasizedColumn =
                _showFirstColumn && column == _firstColumn ||
                _showLastColumn && column == _lastColumn;
            bool top = true, bottom = true, left = true, right = true;
            switch (_palette.BorderLayout) {
                case ExcelTableStyleBorderLayout.Horizontal:
                    left = right = false;
                    break;
                case ExcelTableStyleBorderLayout.OutlineHorizontal:
                    left = right = false;
                    top = row == _firstRow || totals;
                    bottom = row == _lastRow || header;
                    break;
                case ExcelTableStyleBorderLayout.Box:
                    top = row == _firstRow || totals;
                    bottom = row == _lastRow || header;
                    left = column == _firstColumn;
                    right = column == _lastColumn;
                    break;
                case ExcelTableStyleBorderLayout.None:
                    top = bottom = left = right = false;
                    break;
            }

            if (_rightToLeft) (left, right) = (right, left);
            visual = new ExcelTableCellVisual(
                fill,
                header ? _palette.HeaderText : _palette.BodyText,
                header ? _palette.HeaderBold : emphasizedColumn || totals,
                top || bottom || left || right ? _palette.Border : null,
                top, right, bottom, left);
            return true;
        }
    }

    /// <summary>What a table style draws in one cell. A null color leaves the cell's own.</summary>
    internal sealed record ExcelTableCellVisual(string? Fill, string? Text, bool Bold, string? Border,
        bool BorderTop, bool BorderRight, bool BorderBottom, bool BorderLeft) {
        /// <summary>Lines of a color and width of their own, which pivot styles draw.</summary>
        internal ExcelTableEdge? TopEdge { get; init; }
        internal ExcelTableEdge? RightEdge { get; init; }
        internal ExcelTableEdge? BottomEdge { get; init; }
        internal ExcelTableEdge? LeftEdge { get; init; }
        /// <summary>The space before a pivot label in screen points, in place of the indent of its cell.</summary>
        internal double LabelIndent { get; init; }
    }

    /// <summary>A line of a table style, with its width in points.</summary>
    internal sealed record ExcelTableEdge(string Color, double Width);
}
