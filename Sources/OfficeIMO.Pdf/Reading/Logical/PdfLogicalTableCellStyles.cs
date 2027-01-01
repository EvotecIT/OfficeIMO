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
        internal FillRectangle(double left, double top, double right, double bottom, OfficeColor color, double paintOrder, bool hidesBelow) {
            Left = left; Top = top; Right = right; Bottom = bottom; Color = color; PaintOrder = paintOrder; HidesBelow = hidesBelow;
        }
        internal double Left { get; }
        internal double Top { get; }
        internal double Right { get; }
        internal double Bottom { get; }
        internal OfficeColor Color { get; }
        internal double PaintOrder { get; }
        /// <summary>Whether nothing painted before shows anywhere in the area.</summary>
        internal bool HidesBelow { get; }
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
        internal double Left = double.MaxValue;
        internal double Right = double.MinValue;
        internal double FirstLine = double.MinValue;
        internal double LastLine = double.MaxValue;
        internal int Lines;
        internal int LongestLine;
        private int _lineLength;
        internal bool HasText => TotalWeight > 0D;

        /// <summary>Adds a word; words come line by line from top to bottom.</summary>
        internal void AddPlace(double from, double to, double baseline, double fontSize, int length) {
            if (Lines == 0 || LastLine - baseline > fontSize * 0.5D) {
                Lines++;
                _lineLength = length;
            } else _lineLength += length + 1;
            LongestLine = Math.Max(LongestLine, _lineLength);
            Left = Math.Min(Left, from);
            Right = Math.Max(Right, to);
            FirstLine = Math.Max(FirstLine, baseline);
            LastLine = Math.Min(LastLine, baseline);
        }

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

    /// <summary>
    /// Positions along and across the lines of a table whose text can be turned. Along grows in the direction of the
    /// text and across grows towards the top of its letters, so for upright text they are X and Y of user space.
    /// </summary>
    private readonly struct TextAxes {
        private readonly int _quarter;

        internal TextAxes(double rotationDegrees) {
            double turns = Math.Round(rotationDegrees / 90D);
            _quarter = double.IsNaN(turns) || double.IsInfinity(turns) ? 0 : (int)((turns % 4D + 4D) % 4D);
        }

        internal (double Along, double Across) From(double x, double y) => _quarter switch {
            1 => (y, -x),
            2 => (-x, -y),
            3 => (-y, x),
            _ => (x, y)
        };

        /// <summary>The middle of the word on its baseline.</summary>
        internal (double Along, double Across) From(PdfUnderstandingWord word) {
            double x = (word.XStart + word.XEnd) / 2D;
            if (_quarter is 0 or 2) return From(x, word.BaselineY);
            double half = (word.Advance ?? 0D) / 2D;
            return From(x, word.BaselineY + (_quarter == 1 ? half : -half));
        }

        /// <summary>Half the length of the word along its line.</summary>
        internal double HalfLength(PdfUnderstandingWord word) => (_quarter is 0 or 2 ? word.XEnd - word.XStart : word.Advance ?? 0D) / 2D;

        /// <summary>A rule of the page along or across the lines of the table.</summary>
        internal PdfLogicalTableLayout.Rule From(PdfLogicalTableLayout.Rule rule) {
            (double x1, double y1) = rule.Horizontal ? (rule.From, rule.Position) : (rule.Position, rule.From);
            (double x2, double y2) = rule.Horizontal ? (rule.To, rule.Position) : (rule.Position, rule.To);
            (double a1, double c1) = From(x1, y1);
            (double a2, double c2) = From(x2, y2);
            return Math.Abs(a2 - a1) >= Math.Abs(c2 - c1)
                ? new PdfLogicalTableLayout.Rule(true, c1, Math.Min(a1, a2), Math.Max(a1, a2), rule.Color, rule.Width)
                : new PdfLogicalTableLayout.Rule(false, a1, Math.Min(c1, c2), Math.Max(c1, c2), rule.Color, rule.Width);
        }

        internal (double From, double To) GetAlong(PdfVisualBounds user) {
            double first = From(user.Left, user.Top).Along, second = From(user.Right, user.Bottom).Along;
            return (Math.Min(first, second), Math.Max(first, second));
        }

        internal (double Left, double Bottom, double Right, double Top) ToUser(double from, double bottom, double to, double top) => _quarter switch {
            1 => (-top, from, -bottom, to),
            2 => (-to, -top, -from, -bottom),
            3 => (bottom, -to, top, -from),
            _ => (from, bottom, to, top)
        };
    }

    internal static void Assign(PdfReadPage page, IReadOnlyList<PdfLogicalTable> tables, bool headerStylesOnly, CancellationToken cancellationToken) {
        // Styling decides a header only where neither tags nor emphasis did already.
        bool NeedsStyles(PdfLogicalTable table) => table.SourceLines.Count > 0 && table.Columns.Count > 0 && table.Rows.Count > 0 &&
            !(headerStylesOnly && PdfLogicalTableAnalysis.HasExplicitHeaderEvidence(table));
        if (!tables.Any(NeedsStyles)) return;
        List<FillRectangle> fills;
        List<PdfLogicalTableLayout.Rule> rules;
        try {
            (fills, rules) = CollectPaint(page, cancellationToken);
        } catch (Exception exception) when (exception is not OperationCanceledException && exception is not OfficeLimitExceededException { Owner: OfficeLimitOwners.Pdf }) {
            // Styling is best effort; the table content itself is already reconstructed.
            fills = new List<FillRectangle>();
            rules = new List<PdfLogicalTableLayout.Rule>();
        }
        for (int tableIndex = 0; tableIndex < tables.Count; tableIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalTable table = tables[tableIndex];
            if (!NeedsStyles(table)) continue;
            Analyze(page, table, fills, rules, cancellationToken);
        }
    }

    // Only fills and rules matter here, so the page's primitives are visited rather than kept. The table ruling pass
    // usually walks the same primitives first and leaves both on the page. The rules are returned in user space.
    private static (List<FillRectangle> Fills, List<PdfLogicalTableLayout.Rule> Rules) CollectPaint(PdfReadPage page, CancellationToken cancellationToken) {
        List<PdfLogicalTableLayout.Rule> visual;
        if (page.GetCollectedTablePaint() is { } collected) visual = collected.Rules;
        else {
            (double width, double height) = page.GetVisualPageSize();
            double pageArea = Math.Max(1D, width * height);
            collected = (new List<FillRectangle>(), visual = new List<PdfLogicalTableLayout.Rule>());
            page.VisitIdentityVisualPrimitives(primitive => {
                if (TryCreateFill(primitive, pageArea, out FillRectangle fill)) collected.Fills.Add(fill);
                PdfLogicalTableLayout.AddRules(primitive, visual);
            }, cancellationToken);
        }
        var rules = new List<PdfLogicalTableLayout.Rule>(visual.Count);
        if (visual.Count == 0) return (collected.Fills, rules);
        var (box, rotation, userUnit) = page.GetVisualMapping();
        (_, double visualHeight) = PdfVisualCoordinateMapper.GetVisualSize(box, rotation, userUnit);
        Matrix2D inverse = PdfVisualCoordinateMapper.InvertVisualTransform(PdfVisualCoordinateMapper.CreateTransform(box, rotation, userUnit));
        foreach (PdfLogicalTableLayout.Rule rule in visual) {
            (double x1, double y1) = rule.Horizontal ? inverse.Transform(rule.From, visualHeight - rule.Position) : inverse.Transform(rule.Position, visualHeight - rule.From);
            (double x2, double y2) = rule.Horizontal ? inverse.Transform(rule.To, visualHeight - rule.Position) : inverse.Transform(rule.Position, visualHeight - rule.To);
            rules.Add(Math.Abs(x2 - x1) >= Math.Abs(y2 - y1)
                ? new PdfLogicalTableLayout.Rule(true, y1, Math.Min(x1, x2), Math.Max(x1, x2), rule.Color, rule.Width)
                : new PdfLogicalTableLayout.Rule(false, x1, Math.Min(y1, y2), Math.Max(y1, y2), rule.Color, rule.Width));
        }
        return (collected.Fills, rules);
    }

    /// <summary>Reads a solid, mostly opaque fill smaller than most of the page, which can colour a table cell.</summary>
    internal static bool TryCreateFill(PdfPageVisualPrimitive primitive, double pageArea, out FillRectangle fill) {
        fill = default;
        if (primitive.Kind is not (PdfPageVisualPrimitiveKind.Rectangle or PdfPageVisualPrimitiveKind.Path)) return false;
        // A pattern or a computed shading paints over the colour a primitive carries beside it.
        if (!primitive.FillColor.HasValue || primitive.FillGradient != null || primitive.FillRadialGradient != null ||
            primitive.FillTilingPattern is not null || primitive.FunctionPaint is not null || primitive.IsSelfColoredShading) return false;
        if (primitive.FillOpacity is double opacity && opacity < 0.5D) return false;
        OfficeColor color = primitive.FillColor.Value;
        if (color.A < 128) return false;
        double left = Math.Min(primitive.X, primitive.X + primitive.Width);
        double top = Math.Min(primitive.Y, primitive.Y + primitive.Height);
        double right = left + Math.Abs(primitive.Width), bottom = top + Math.Abs(primitive.Height);
        // The bars of a chart can reach far beyond the part of them its clip shows.
        if (primitive.ClipPath is { } clip) {
            left = Math.Max(left, clip.X);
            top = Math.Max(top, clip.Y);
            right = Math.Min(right, clip.X + clip.Width);
            bottom = Math.Min(bottom, clip.Y + clip.Height);
        }
        if (right - left < 1D || bottom - top < 1D || (right - left) * (bottom - top) >= pageArea * 0.8D) return false;
        bool hidesBelow = primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle && color.A == byte.MaxValue && primitive.FillOpacity is null or >= 1D &&
            primitive.ClipPath is null or { IsRectangle: true, IsExact: true, ContainsTextClipping: false };
        fill = new FillRectangle(left, top, right, bottom, color, primitive.PaintOrder, hidesBelow);
        return true;
    }

    private static void Analyze(
        PdfReadPage page,
        PdfLogicalTable table,
        List<FillRectangle> fills,
        List<PdfLogicalTableLayout.Rule> rules,
        CancellationToken cancellationToken) {
        int rowCount = table.Rows.Count;
        int columnCount = table.Columns.Count;
        var cells = new CellAccumulator?[rowCount, columnCount];
        var lines = new PdfUnderstandingLine[table.SourceLines.Count];
        for (int index = 0; index < lines.Length; index++) lines[index] = table.SourceLines[index];
        // The page mapping is read once, on the first cell that needs it.
        (PdfPageBox Box, int RotationDegrees, double UserUnit)? mapping = null;
        // Words keep their user-space positions, also in a table with visual bounds. The table is read along its text.
        bool visualTable = table.CoordinateSpace == PdfTableCoordinateSpace.VisualTopLeft;
        var axes = new TextAxes(visualTable ? lines[0].RotationDegrees : 0D);
        var columns = new (double From, double To)[columnCount];
        for (int index = 0; index < columnCount; index++) {
            PdfLogicalTableColumn column = table.Columns[index];
            if (!visualTable) {
                columns[index] = (Math.Min(column.From, column.To), Math.Max(column.From, column.To));
                continue;
            }
            var (box, rotation, userUnit) = mapping ??= page.GetVisualMapping();
            PdfLogicalVisualBounds? bounds = column.VisualBounds;
            columns[index] = axes.GetAlong(PdfVisualCoordinateMapper.TransformVisualBoundsToUser(box, rotation,
                bounds?.Left ?? column.From, bounds?.Top ?? table.YTop, bounds?.Right ?? column.To, bounds?.Bottom ?? table.YBottom, userUnit));
        }
        PdfStableSort.Sort(lines, (left, right) => {
            (double leftAlong, double leftAcross) = visualTable ? axes.From(left.Words[0]) : (left.XStart, left.BaselineY);
            (double rightAlong, double rightAcross) = visualTable ? axes.From(right.Words[0]) : (right.XStart, right.BaselineY);
            int order = rightAcross.CompareTo(leftAcross);
            return order != 0 ? order : leftAlong.CompareTo(rightAlong);
        });
        var matcher = new CellMatcher(table, rowCount, columnCount);
        foreach (PdfUnderstandingLine line in lines) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (PdfUnderstandingWord word in line.Words) {
                string text = word.Text.Trim();
                if (text.Length == 0) continue;
                (double along, double across) = axes.From(word);
                if (!matcher.TryFind(FindColumn(columns, along), text, out int row, out int column)) continue;
                CellAccumulator cell = cells[row, column] ??= new CellAccumulator();
                double fontSize = Math.Max(1D, word.FontSize);
                cell.Bottom = Math.Min(cell.Bottom, across - fontSize * 0.25D);
                cell.Top = Math.Max(cell.Top, across + fontSize * 0.8D);
                IReadOnlyList<PdfTextSpan> runs = word.SourceRuns;
                double weight = Math.Max(1, text.Length);
                PdfTextSpan? run = runs.Count > 0 ? runs[0] : null;
                cell.TotalWeight += weight;
                cell.AddFontSize(fontSize);
                double half = axes.HalfLength(word);
                cell.AddPlace(along - half, along + half, across, fontSize, text.Length);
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
                (double from, double to) = columns[column];
                double bottom = cell?.HasText == true ? cell.Bottom : rowBottom;
                double top = cell?.HasText == true ? cell.Top : rowTop;
                OfficeColor? fill = null;
                if (top > bottom && to > from) {
                    var (box, rotation, userUnit) = mapping ??= page.GetVisualMapping();
                    (double left, double low, double right, double high) = axes.ToUser(from, bottom, to, top);
                    PdfVisualBounds visual = PdfVisualCoordinateMapper.TransformBounds(box, rotation, left, low, right, high, userUnit);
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
        table.CellStyles = Array.AsReadOnly(rows);
        table.Layout = ReadLayout();

        PdfLogicalTableLayout ReadLayout() {
            var texts = new PdfLogicalTableCellText?[rowCount, columnCount];
            double left = double.MaxValue, right = double.MinValue, bottom = double.MaxValue, top = double.MinValue;
            for (int row = 0; row < rowCount; row++) {
                for (int column = 0; column < columnCount; column++) {
                    if (cells[row, column] is not { HasText: true } cell) continue;
                    texts[row, column] = new PdfLogicalTableCellText(cell.Left, cell.Right, cell.FirstLine, cell.LastLine, rows[row][column]!.FontSize!.Value,
                        cell.Lines, cell.LongestLine);
                    left = Math.Min(left, cell.Left); right = Math.Max(right, cell.Right);
                    bottom = Math.Min(bottom, cell.LastLine); top = Math.Max(top, cell.FirstLine);
                }
            }
            const double Reach = 60D;
            var near = new List<PdfLogicalTableLayout.Rule>();
            foreach (PdfLogicalTableLayout.Rule source in rules) {
                PdfLogicalTableLayout.Rule rule = axes.From(source);
                (double low, double high, double from, double to) = rule.Horizontal ? (bottom, top, left, right) : (left, right, bottom, top);
                if (rule.Position >= low - Reach && rule.Position <= high + Reach && rule.From <= to + Reach && rule.To >= from - Reach) near.Add(rule);
            }
            return PdfLogicalTableLayout.Create(columns, texts, near, table.CellSpans, (row, column) => rows[row][column]?.FillColor is not null);
        }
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

    private static int FindColumn((double From, double To)[] columns, double along) {
        int best = 0;
        double bestDistance = double.MaxValue;
        for (int index = 0; index < columns.Length; index++) {
            (double from, double to) = columns[index];
            double distance = along < from ? from - along : along > to ? along - to : 0D;
            if (distance < bestDistance) {
                best = index;
                bestDistance = distance;
            }
        }
        return best;
    }

    /// <summary>Finds the cell each word of a table was read into. A word is matched with the text no earlier word took.</summary>
    private sealed class CellMatcher {
        // No table has this many rows without text one after the other.
        private const int MaximumRowsAhead = 64;
        private readonly string[,] _remaining;
        private readonly int _rowCount;
        private readonly int _columnCount;
        private int _row;

        internal CellMatcher(PdfLogicalTable table, int rowCount, int columnCount) {
            _rowCount = rowCount;
            _columnCount = columnCount;
            _remaining = new string[rowCount, columnCount];
            for (int row = 0; row < rowCount; row++) {
                IReadOnlyList<string> cells = table.Rows[row];
                for (int column = 0; column < columnCount; column++) _remaining[row, column] = column < cells.Count ? cells[column] ?? string.Empty : string.Empty;
            }
        }

        internal bool TryFind(int place, string text, out int row, out int column) {
            // Rows are read from top to bottom. The text of a cell over several rows can stand beside a later one.
            if (TryTake(row = _row, column = place, text)) return true;
            for (row = _row - 1; row >= 0 && _remaining[row + 1, place].Length == 0; row--) if (TryTake(row, place, text)) return true;
            int end = Math.Min(_rowCount, _row + MaximumRowsAhead);
            for (row = _row; row < end; row++) {
                // Text that runs over its column, or is centred over several, starts in another one.
                for (int distance = row == _row ? 1 : 0; distance < _columnCount; distance++) {
                    if (TryTake(row, column = place - distance, text) || distance > 0 && TryTake(row, column = place + distance, text)) {
                        _row = row;
                        return true;
                    }
                }
            }
            return false;
        }

        private bool TryTake(int row, int column, string text) {
            if (column < 0 || column >= _columnCount || _remaining[row, column].Length < text.Length) return false;
            string remaining = _remaining[row, column];
            int index = remaining.IndexOf(text, StringComparison.Ordinal);
            if (index < 0) return false;
            _remaining[row, column] = remaining.Remove(index, text.Length).Trim();
            return true;
        }
    }
}
