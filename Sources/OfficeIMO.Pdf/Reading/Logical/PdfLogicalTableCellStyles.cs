using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Visible styling of one reconstructed table cell, taken from the source text runs and cell fill.</summary>
internal sealed class PdfLogicalTableCellStyle {
    internal PdfLogicalTableCellStyle(OfficeColor? fillColor, OfficeColor? textColor, bool isBold, bool isItalic, double? fontSize, string? fontName) {
        FillColor = fillColor;
        TextColor = textColor;
        IsBold = isBold;
        IsItalic = isItalic;
        FontSize = fontSize;
        FontName = fontName;
    }

    /// <summary>Opaque background painted under the cell, or null when the cell is unfilled or white.</summary>
    internal OfficeColor? FillColor { get; }

    /// <summary>Dominant text colour of the cell runs.</summary>
    internal OfficeColor? TextColor { get; }

    internal bool IsBold { get; }

    internal bool IsItalic { get; }

    internal double? FontSize { get; }

    /// <summary>PostScript base font name of the dominant run.</summary>
    internal string? FontName { get; }

    internal bool HasVisibleStyle => FillColor.HasValue || IsBold;
}

/// <summary>Reads cell fills and text styling for logical tables from the page that produced them.</summary>
internal static class PdfLogicalTableCellStyleAnalysis {
    internal readonly struct FillRectangle {
        internal FillRectangle(double left, double top, double right, double bottom, OfficeColor color, double paintOrder) {
            Left = left; Top = top; Right = right; Bottom = bottom; Color = color; PaintOrder = paintOrder;
        }
        internal double Left { get; }
        internal double Top { get; }
        internal double Right { get; }
        internal double Bottom { get; }
        internal OfficeColor Color { get; }
        internal double PaintOrder { get; }
        internal bool Contains(double x, double y) => x >= Left && x <= Right && y >= Top && y <= Bottom;
    }

    private sealed class CellAccumulator {
        // Weights by colour and by font in first-seen order; a cell rarely has more than one of each.
        private OfficeColor[]? _colors;
        private double[]? _colorWeights;
        private int _colorCount;
        private string[]? _fonts;
        private double[]? _fontWeights;
        private int _fontCount;
        private double[] _fontSizes = new double[4];
        private int _fontSizeCount;
        internal double BoldWeight;
        internal double ItalicWeight;
        internal double TotalWeight;
        internal double Bottom = double.MaxValue;
        internal double Top = double.MinValue;
        internal bool HasText => TotalWeight > 0D;

        internal void AddFontSize(double size) {
            if (_fontSizeCount == _fontSizes.Length) Array.Resize(ref _fontSizes, _fontSizes.Length * 2);
            _fontSizes[_fontSizeCount++] = size;
        }

        /// <summary>The middle font size; sorts the collected sizes in place.</summary>
        internal double MedianFontSize() {
            Array.Sort(_fontSizes, 0, _fontSizeCount);
            return _fontSizes[_fontSizeCount / 2];
        }

        internal void AddColor(OfficeColor color, double weight) {
            for (int index = 0; index < _colorCount; index++) {
                if (EqualityComparer<OfficeColor>.Default.Equals(_colors![index], color)) {
                    _colorWeights![index] += weight;
                    return;
                }
            }
            if (_colors == null) {
                _colors = new OfficeColor[2];
                _colorWeights = new double[2];
            } else if (_colorCount == _colors.Length) {
                Array.Resize(ref _colors, _colorCount * 2);
                Array.Resize(ref _colorWeights, _colorCount * 2);
            }
            _colors[_colorCount] = color;
            _colorWeights![_colorCount++] = weight;
        }

        internal void AddFont(string font, double weight) {
            for (int index = 0; index < _fontCount; index++) {
                if (string.Equals(_fonts![index], font, StringComparison.Ordinal)) {
                    _fontWeights![index] += weight;
                    return;
                }
            }
            if (_fonts == null) {
                _fonts = new string[2];
                _fontWeights = new double[2];
            } else if (_fontCount == _fonts.Length) {
                Array.Resize(ref _fonts, _fontCount * 2);
                Array.Resize(ref _fontWeights, _fontCount * 2);
            }
            _fonts[_fontCount] = font;
            _fontWeights![_fontCount++] = weight;
        }

        /// <summary>The heaviest colour; the first one seen wins a tie.</summary>
        internal OfficeColor? DominantColor() {
            if (_colorCount == 0) return null;
            return _colors![IndexOfHeaviest(_colorWeights!, _colorCount)];
        }

        /// <summary>The heaviest font; the first one seen wins a tie.</summary>
        internal string? DominantFont() {
            if (_fontCount == 0) return null;
            return _fonts![IndexOfHeaviest(_fontWeights!, _fontCount)];
        }

        private static int IndexOfHeaviest(double[] weights, int count) {
            int best = 0;
            for (int index = 1; index < count; index++) {
                if (weights[index].CompareTo(weights[best]) > 0) best = index;
            }
            return best;
        }
    }

    internal static void Assign(PdfReadPage page, IReadOnlyList<PdfLogicalTable> tables, bool headerStylesOnly, CancellationToken cancellationToken) {
        // Styling decides a header only where neither tags nor emphasis did already.
        bool NeedsStyles(PdfLogicalTable table) => table.SourceLines.Count > 0 && table.Columns.Count > 0 && table.Rows.Count > 0 &&
            !(headerStylesOnly && PdfLogicalTableAnalysis.HasExplicitHeaderEvidence(table));
        if (!tables.Any(NeedsStyles)) return;
        List<FillRectangle> fills;
        try {
            fills = CollectFills(page, cancellationToken);
        } catch (Exception exception) when (exception is not OperationCanceledException && exception is not OfficeLimitExceededException { Owner: OfficeLimitOwners.Pdf }) {
            // Styling is best effort; the table content itself is already reconstructed.
            fills = new List<FillRectangle>();
        }
        for (int tableIndex = 0; tableIndex < tables.Count; tableIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalTable table = tables[tableIndex];
            if (!NeedsStyles(table)) continue;
            table.CellStyles = Analyze(page, table, fills, cancellationToken);
        }
    }

    // Only filled rectangles and paths matter here, so the page's primitives are visited rather than kept. The
    // table ruling pass usually walks the same primitives first and leaves the fills on the page.
    private static List<FillRectangle> CollectFills(PdfReadPage page, CancellationToken cancellationToken) {
        if (page.GetCollectedTableFills() is { } collected) return collected;
        (double width, double height) = page.GetVisualPageSize();
        double pageArea = Math.Max(1D, width * height);
        var result = new List<FillRectangle>();
        page.VisitIdentityVisualPrimitives(primitive => {
            if (TryCreateFill(primitive, pageArea, out FillRectangle fill)) result.Add(fill);
        }, cancellationToken);
        return result;
    }

    /// <summary>Reads a solid, mostly opaque fill smaller than most of the page, which can colour a table cell.</summary>
    internal static bool TryCreateFill(PdfPageVisualPrimitive primitive, double pageArea, out FillRectangle fill) {
        fill = default;
        if (primitive.Kind is not (PdfPageVisualPrimitiveKind.Rectangle or PdfPageVisualPrimitiveKind.Path)) return false;
        if (!primitive.FillColor.HasValue || primitive.FillGradient != null || primitive.FillRadialGradient != null) return false;
        if (primitive.FillOpacity is double opacity && opacity < 0.5D) return false;
        OfficeColor color = primitive.FillColor.Value;
        if (color.A < 128) return false;
        double w = Math.Abs(primitive.Width), h = Math.Abs(primitive.Height);
        if (w < 1D || h < 1D || w * h >= pageArea * 0.8D) return false;
        double left = Math.Min(primitive.X, primitive.X + primitive.Width);
        double top = Math.Min(primitive.Y, primitive.Y + primitive.Height);
        fill = new FillRectangle(left, top, left + w, top + h, color, primitive.PaintOrder);
        return true;
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<IReadOnlyList<PdfLogicalTableCellStyle?>> Analyze(
        PdfReadPage page,
        PdfLogicalTable table,
        List<FillRectangle> fills,
        CancellationToken cancellationToken) {
        int rowCount = table.Rows.Count;
        int columnCount = table.Columns.Count;
        var cells = new CellAccumulator?[rowCount, columnCount];
        var lines = new PdfUnderstandingLine[table.SourceLines.Count];
        for (int index = 0; index < lines.Length; index++) lines[index] = table.SourceLines[index];
        PdfStableSort.Sort(lines, static (left, right) => {
            int order = right.BaselineY.CompareTo(left.BaselineY);
            return order != 0 ? order : left.XStart.CompareTo(right.XStart);
        });
        // The page mapping is read once, on the first cell that needs it.
        (PdfPageBox Box, int RotationDegrees, double UserUnit)? mapping = null;
        int rowCursor = 0;
        foreach (PdfUnderstandingLine line in lines) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (PdfUnderstandingWord word in line.Words) {
                string text = word.Text.Trim();
                if (text.Length == 0) continue;
                int column = FindColumn(table, (word.XStart + word.XEnd) / 2D);
                int row = FindRow(table, column, text, rowCursor);
                if (row < 0) continue;
                rowCursor = row;
                CellAccumulator cell = cells[row, column] ??= new CellAccumulator();
                double fontSize = Math.Max(1D, word.FontSize);
                cell.Bottom = Math.Min(cell.Bottom, word.BaselineY - fontSize * 0.25D);
                cell.Top = Math.Max(cell.Top, word.BaselineY + fontSize * 0.8D);
                IReadOnlyList<PdfTextSpan> runs = word.SourceRuns;
                double weight = Math.Max(1, text.Length);
                PdfTextSpan? run = runs.Count > 0 ? runs[0] : null;
                cell.TotalWeight += weight;
                cell.AddFontSize(fontSize);
                if (run == null) continue;
                if (run.Bold) cell.BoldWeight += weight;
                if (run.Italic) cell.ItalicWeight += weight;
                if (run.Color.HasValue) cell.AddColor(run.Color.Value, weight);
                if (!string.IsNullOrWhiteSpace(run.BaseFont)) cell.AddFont(run.BaseFont!, weight);
            }
        }

        var rows = new IReadOnlyList<PdfLogicalTableCellStyle?>[rowCount];
        for (int row = 0; row < rowCount; row++) {
            double rowBottom = double.MaxValue, rowTop = double.MinValue;
            for (int column = 0; column < columnCount; column++) {
                CellAccumulator? cell = cells[row, column];
                if (cell?.HasText != true) continue;
                rowBottom = Math.Min(rowBottom, cell!.Bottom);
                rowTop = Math.Max(rowTop, cell.Top);
            }
            var styles = new PdfLogicalTableCellStyle?[columnCount];
            for (int column = 0; column < columnCount; column++) {
                CellAccumulator? cell = cells[row, column];
                PdfLogicalTableColumn source = table.Columns[column];
                double left = Math.Min(source.From, source.To), right = Math.Max(source.From, source.To);
                double bottom = cell?.HasText == true ? cell.Bottom : rowBottom;
                double top = cell?.HasText == true ? cell.Top : rowTop;
                OfficeColor? fill = null;
                if (top > bottom && right > left) {
                    var (box, rotation, userUnit) = mapping ??= page.GetVisualMapping();
                    PdfVisualBounds visual = PdfVisualCoordinateMapper.TransformBounds(box, rotation, left, bottom, right, top, userUnit);
                    fill = FindFill(fills, (visual.Left + visual.Right) / 2D, (visual.Top + visual.Bottom) / 2D);
                }
                if (cell?.HasText != true) {
                    styles[column] = fill.HasValue ? new PdfLogicalTableCellStyle(fill, null, false, false, null, null) : null;
                    continue;
                }
                styles[column] = new PdfLogicalTableCellStyle(
                    fill,
                    cell!.DominantColor(),
                    cell.BoldWeight * 2D > cell.TotalWeight,
                    cell.ItalicWeight * 2D > cell.TotalWeight,
                    cell.MedianFontSize(),
                    cell.DominantFont());
            }
            rows[row] = Array.AsReadOnly(styles);
        }
        return Array.AsReadOnly(rows);
    }

    private static OfficeColor? FindFill(List<FillRectangle> fills, double x, double y) {
        FillRectangle? best = null;
        for (int index = 0; index < fills.Count; index++) {
            FillRectangle fill = fills[index];
            if (!fill.Contains(x, y)) continue;
            if (best == null || fill.PaintOrder >= best.Value.PaintOrder) best = fill;
        }
        if (best == null) return null;
        OfficeColor color = best.Value.Color;
        // White fills are the page colour; they carry no visible styling of their own.
        return color.R >= 250 && color.G >= 250 && color.B >= 250 ? null : color;
    }

    private static int FindColumn(PdfLogicalTable table, double x) {
        int best = 0;
        double bestDistance = double.MaxValue;
        for (int index = 0; index < table.Columns.Count; index++) {
            PdfLogicalTableColumn column = table.Columns[index];
            double left = Math.Min(column.From, column.To), right = Math.Max(column.From, column.To);
            double distance = x < left ? left - x : x > right ? x - right : 0D;
            if (distance < bestDistance) {
                best = index;
                bestDistance = distance;
            }
        }
        return best;
    }

    private static int FindRow(PdfLogicalTable table, int column, string text, int start) {
        // Rows are reconstructed top to bottom, so search forward from the current row first.
        for (int row = start; row < table.Rows.Count; row++) {
            if (CellContains(table, row, column, text)) return row;
        }
        for (int row = start - 1; row >= 0; row--) {
            if (CellContains(table, row, column, text)) return row;
        }
        return -1;
    }

    private static bool CellContains(PdfLogicalTable table, int row, int column, string text) {
        IReadOnlyList<string> cells = table.Rows[row];
        return column < cells.Count && cells[column] != null && ContainsOrdinal(cells[column], text);
    }

    private static bool ContainsOrdinal(string value, string candidate) {
#if NETSTANDARD2_0 || NETFRAMEWORK
        return value.IndexOf(candidate, StringComparison.Ordinal) >= 0;
#else
        return value.Contains(candidate, StringComparison.Ordinal);
#endif
    }
}
