using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// The winning border of every edge of a collapsed grid. A regular table borders nearly every edge with a few
    /// different borders, so each edge holds the number of its border. A table whose rows fill only a small part of
    /// the grid keeps the edges it borders in a map instead.
    /// </summary>
    private sealed class CollapsedBorderGrid {
        // Borders found by comparing them one after another; more different borders are found through a map.
        private const int MaximumComparedBorders = 8;
        private readonly int _columnCount;
        private readonly int _rowCount;
        private readonly Dictionary<CollapsedBorderKey, CollapsedBorderCandidate>? _sparse;
        private readonly int[]?[]? _rows;
        private CollapsedBorderPrecedence[]?[]? _precedence;
        private readonly List<HtmlRenderBorderSide> _borders = new();
        private Dictionary<(double Width, string Style, OfficeColor Color), int>? _borderNumbers;

        internal CollapsedBorderGrid(int rowCount, int columnCount, int cellCount) {
            _rowCount = rowCount;
            _columnCount = columnCount;
            if ((long)cellCount * 4L < (long)rowCount * columnCount) {
                _sparse = new Dictionary<CollapsedBorderKey, CollapsedBorderCandidate>();
                return;
            }
            // Each row holds its top edges and then its left and right edges; the last one has only the bottom of the table.
            _rows = new int[rowCount + 1][];
            _precedence = new CollapsedBorderPrecedence[rowCount + 1][];
        }

        internal int Count { get; private set; }

        /// <summary>Reads the winner with the values that decide a conflict.</summary>
        internal bool TryGetCandidate(CollapsedBorderKey key, out CollapsedBorderCandidate candidate) {
            if (_sparse != null) return _sparse.TryGetValue(key, out candidate);
            candidate = default;
            if (!TryLocate(key, out int row, out int slot) || _rows![row] is not { } numbers || numbers[slot] == 0) return false;
            CollapsedBorderPrecedence precedence = _precedence![row]![slot];
            candidate = new CollapsedBorderCandidate(_borders[numbers[slot] - 1], precedence.Origin, precedence.SourceOrder,
                precedence.InlineStart, precedence.BlockStart);
            return true;
        }

        internal bool TryGetBorder(CollapsedBorderKey key, out HtmlRenderBorderSide border) {
            border = default;
            if (_sparse != null) {
                if (!_sparse.TryGetValue(key, out CollapsedBorderCandidate candidate)) return false;
                border = candidate.Border;
                return true;
            }
            if (!TryLocate(key, out int row, out int slot) || _rows![row] is not { } numbers || numbers[slot] == 0) return false;
            border = _borders[numbers[slot] - 1];
            return true;
        }

        internal void Set(CollapsedBorderKey key, CollapsedBorderCandidate candidate) {
            if (_sparse != null) {
                _sparse[key] = candidate;
                Count = _sparse.Count;
                return;
            }
            if (!TryLocate(key, out int row, out int slot)) throw new ArgumentOutOfRangeException(nameof(key));
            int[] numbers = _rows![row] ??= new int[2 * _columnCount + 1];
            CollapsedBorderPrecedence[] precedence = _precedence![row] ??= new CollapsedBorderPrecedence[2 * _columnCount + 1];
            if (numbers[slot] == 0) Count++;
            numbers[slot] = NumberOf(candidate.Border) + 1;
            precedence[slot] = new CollapsedBorderPrecedence(candidate);
        }

        internal void Remove(CollapsedBorderKey key) {
            if (_sparse != null) {
                _sparse.Remove(key);
                Count = _sparse.Count;
            } else if (TryLocate(key, out int row, out int slot) && _rows![row] is { } numbers && numbers[slot] != 0) {
                numbers[slot] = 0;
                Count--;
            }
        }

        /// <summary>Drops what only resolving conflicts reads.</summary>
        internal void Complete() {
            _precedence = null;
            _borderNumbers = null;
        }

        private bool TryLocate(CollapsedBorderKey key, out int row, out int slot) {
            row = key.Horizontal ? key.Boundary : key.Segment;
            int column = key.Horizontal ? key.Segment : key.Boundary;
            slot = key.Horizontal ? column : _columnCount + column;
            return row >= 0 && column >= 0 && (key.Horizontal ? row <= _rowCount && column < _columnCount
                : row < _rowCount && column <= _columnCount);
        }

        // Borders compare as equal within a tolerance, so only exactly the same border shares a number.
        private int NumberOf(HtmlRenderBorderSide border) {
            for (int index = 0; index < _borders.Count && index < MaximumComparedBorders; index++) {
                HtmlRenderBorderSide known = _borders[index];
                if (known.Width.Equals(border.Width) && known.Color == border.Color && known.Style == border.Style) return index;
            }
            if (_borders.Count >= MaximumComparedBorders) {
                _borderNumbers ??= new();
                var key = (border.Width, border.Style, border.Color);
                if (_borderNumbers.TryGetValue(key, out int number)) return number;
                _borderNumbers.Add(key, _borders.Count);
            }
            _borders.Add(border);
            return _borders.Count - 1;
        }
    }

    private readonly struct CollapsedBorderPrecedence {
        internal CollapsedBorderPrecedence(CollapsedBorderCandidate candidate) {
            Origin = candidate.Origin;
            SourceOrder = candidate.SourceOrder;
            InlineStart = candidate.InlineStart;
            BlockStart = candidate.BlockStart;
        }

        internal CollapsedBorderOrigin Origin { get; }
        internal int SourceOrder { get; }
        internal int InlineStart { get; }
        internal int BlockStart { get; }
    }

    /// <summary>The place of each cell in a collapsed grid and the half borders around it.</summary>
    private sealed class CollapsedTableCells {
        private const int MaximumComparedInsets = 16;
        private readonly Dictionary<TableFormattingCell, int> _indexes;
        private readonly List<CollapsedTableCellPlacement> _placements;
        private readonly List<HtmlRenderBorderInsets> _insets = new();
        private int[] _insetNumbers = Array.Empty<int>();

        internal CollapsedTableCells(int cellCount) {
            _indexes = new Dictionary<TableFormattingCell, int>(cellCount);
            _placements = new List<CollapsedTableCellPlacement>(cellCount);
        }

        internal IReadOnlyList<CollapsedTableCellPlacement> Placements => _placements;

        internal void Add(TableFormattingCell cell, CollapsedTableCellPlacement placement) {
            _indexes.Add(cell, _placements.Count);
            _placements.Add(placement);
        }

        /// <summary>Keeps the insets of the cell at a position in <see cref="Placements"/>.</summary>
        internal void SetInsets(int index, HtmlRenderBorderInsets insets) {
            if (_insetNumbers.Length == 0) _insetNumbers = new int[_placements.Count];
            int number = 0;
            while (number < _insets.Count && number < MaximumComparedInsets && !_insets[number].Equals(insets)) number++;
            if (number == _insets.Count || number == MaximumComparedInsets) {
                number = _insets.Count;
                _insets.Add(insets);
            }
            _insetNumbers[index] = number;
        }

        internal bool TryGetInsets(TableFormattingCell cell, out HtmlRenderBorderInsets insets) {
            bool found = _indexes.TryGetValue(cell, out int index);
            insets = found ? _insets[_insetNumbers[index]] : default;
            return found;
        }

        internal bool TryGetPlacement(TableFormattingCell cell, out CollapsedTableCellPlacement placement) {
            bool found = _indexes.TryGetValue(cell, out int index);
            placement = found ? _placements[index] : default;
            return found;
        }
    }
}
