using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>One drawn side of a table cell. The width is in points and zero where nothing is drawn.</summary>
internal readonly record struct PdfLogicalTableBorder(OfficeColor Color, double Width) {
    internal bool IsDrawn => Width > 0D;
}

/// <summary>The four sides of a table cell.</summary>
internal readonly record struct PdfLogicalTableCellBorders(PdfLogicalTableBorder Left, PdfLogicalTableBorder Top,
    PdfLogicalTableBorder Right, PdfLogicalTableBorder Bottom) {
    internal bool IsDrawn => Left.IsDrawn || Top.IsDrawn || Right.IsDrawn || Bottom.IsDrawn;
}

/// <summary>
/// Cells that are one cell on the page. The text stands in the table's row and column given here, which need not be
/// the top left one: a heading centred over its columns is read into the column below its middle.
/// </summary>
internal readonly record struct PdfLogicalTableMergedCell(int Row, int Column, int RowSpan, int ColumnSpan, int TextRow, int TextColumn, bool IsCentered);

/// <summary>Where a cell's text stands along and across the rows of its table, and how it breaks into lines.</summary>
internal readonly record struct PdfLogicalTableCellText(double Left, double Right, double FirstLine, double LastLine, double FontSize,
    int Lines, int LongestLine);

/// <summary>
/// The rules drawn around the cells of a logical table and the merged cells they show, read from the page. The rows and
/// texts of the table are settled before; this only says how they stand on the page.
/// </summary>
internal sealed class PdfLogicalTableLayout {
    // Rules this close to a boundary belong to it, as do the pieces and the two lines of a double rule.
    private const double BoundaryTolerance = 2.5D;
    private const double MinimumRuleLength = 3D;
    private const double MaximumRuleWidth = 3.1D;
    // Group headings stand above the last header row, and headers rarely have more rows than this.
    internal const int MaximumHeaderRows = 5;

    /// <summary>A straight rule of the page, in visual coordinates or along and across the rows of a table.</summary>
    internal readonly record struct Rule(bool Horizontal, double Position, double From, double To, OfficeColor Color, double Width);

    private enum Side : byte { Open, Broken, Drawn }

    private readonly PdfLogicalTableCellBorders[]? _borders;
    private readonly PdfLogicalTableCellText?[,] _texts;
    private readonly int _columnCount;

    private PdfLogicalTableLayout(int columnCount, PdfLogicalTableCellText?[,] texts, PdfLogicalTableCellBorders[]? borders,
        IReadOnlyList<PdfLogicalTableMergedCell> mergedCells) {
        _columnCount = columnCount;
        _texts = texts;
        _borders = borders;
        MergedCells = mergedCells;
        if (borders is not null) HasBorders = Array.Exists(borders, static cell => cell.IsDrawn);
    }

    internal IReadOnlyList<PdfLogicalTableMergedCell> MergedCells { get; }

    internal bool HasBorders { get; }

    internal PdfLogicalTableCellBorders GetBorders(int row, int column) => _borders is null ? default : _borders[row * _columnCount + column];

    /// <summary>The number of lines the cell's text takes on the page, or zero without text.</summary>
    internal int GetLineCount(int row, int column) => _texts[row, column]?.Lines ?? 0;

    /// <summary>The characters of the longest line of the cell's text.</summary>
    internal int GetLongestLine(int row, int column) => _texts[row, column]?.LongestLine ?? 0;

    /// <summary>Adds the rules a primitive draws: strokes along the axes and filled strips no wider than a border.</summary>
    internal static void AddRules(PdfPageVisualPrimitive primitive, List<Rule> rules) {
        if (primitive.Kind is not (PdfPageVisualPrimitiveKind.Rectangle or PdfPageVisualPrimitiveKind.Path or PdfPageVisualPrimitiveKind.Line)) return;
        double clipLeft = double.MinValue, clipTop = double.MinValue, clipRight = double.MaxValue, clipBottom = double.MaxValue;
        if (primitive.ClipPath is PdfPageClipPath clip) {
            if (clip.ContainsTextClipping) return;
            (clipLeft, clipTop, clipRight, clipBottom) = (clip.X, clip.Y, clip.X + clip.Width, clip.Y + clip.Height);
        }
        if (primitive.HasFillPaint && primitive.Kind != PdfPageVisualPrimitiveKind.Line && primitive.FillColor is { A: >= 128 } fill &&
            (primitive.FillOpacity ?? 1D) >= 0.5D && primitive.FillGradient is null && primitive.FillRadialGradient is null && primitive.FillTilingPattern is null) {
            if (primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle) {
                AddStrip(primitive.X, primitive.Y, primitive.X + primitive.Width, primitive.Y + primitive.Height);
            } else {
                double left = 0D, top = 0D, right = 0D, bottom = 0D;
                bool straight = false;
                foreach (OfficePathCommand command in primitive.PathCommands) {
                    if (command.Kind == OfficePathCommandKind.MoveTo) {
                        if (straight) AddStrip(left, top, right, bottom);
                        (left, top, right, bottom, straight) = (command.Point.X, command.Point.Y, command.Point.X, command.Point.Y, true);
                    } else if (command.Kind == OfficePathCommandKind.LineTo) {
                        left = Math.Min(left, command.Point.X); right = Math.Max(right, command.Point.X);
                        top = Math.Min(top, command.Point.Y); bottom = Math.Max(bottom, command.Point.Y);
                    } else if (command.Kind != OfficePathCommandKind.Close) straight = false;
                }
                if (straight) AddStrip(left, top, right, bottom);
            }

            void AddStrip(double x1, double y1, double x2, double y2) {
                double w = Math.Abs(x2 - x1), h = Math.Abs(y2 - y1);
                if (Math.Min(w, h) > MaximumRuleWidth) return;
                if (w > h) Add(Math.Min(x1, x2), (y1 + y2) / 2D, Math.Max(x1, x2), (y1 + y2) / 2D, fill, h);
                else Add((x1 + x2) / 2D, Math.Min(y1, y2), (x1 + x2) / 2D, Math.Max(y1, y2), fill, w);
            }
        }
        if (!primitive.HasStrokePaint || primitive.StrokeColor is not { A: >= 128 } stroke || (primitive.StrokeOpacity ?? 1D) < 0.5D ||
            primitive.StrokeWidth > MaximumRuleWidth) return;
        double width = primitive.StrokeWidth;
        if (primitive.Kind == PdfPageVisualPrimitiveKind.Line) Add(primitive.X1, primitive.Y1, primitive.X2, primitive.Y2, stroke, width);
        else if (primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle) {
            double right = primitive.X + primitive.Width, bottom = primitive.Y + primitive.Height;
            Add(primitive.X, primitive.Y, right, primitive.Y, stroke, width);
            Add(primitive.X, bottom, right, bottom, stroke, width);
            Add(primitive.X, primitive.Y, primitive.X, bottom, stroke, width);
            Add(right, primitive.Y, right, bottom, stroke, width);
        } else {
            OfficePoint start = default, previous = default;
            foreach (OfficePathCommand command in primitive.PathCommands) {
                if (command.Kind == OfficePathCommandKind.MoveTo) start = previous = command.Point;
                else if (command.Kind == OfficePathCommandKind.LineTo) {
                    Add(previous.X, previous.Y, command.Point.X, command.Point.Y, stroke, width);
                    previous = command.Point;
                } else if (command.Kind == OfficePathCommandKind.Close) {
                    Add(previous.X, previous.Y, start.X, start.Y, stroke, width);
                    previous = start;
                } else previous = command.Point;
            }
        }

        void Add(double x1, double y1, double x2, double y2, OfficeColor color, double thickness) {
            double dx = Math.Abs(x2 - x1), dy = Math.Abs(y2 - y1);
            bool horizontal = dx >= dy;
            if (Math.Min(dx, dy) > 0.5D) return;
            double position = horizontal ? (y1 + y2) / 2D : (x1 + x2) / 2D;
            double from = horizontal ? Math.Max(Math.Min(x1, x2), clipLeft) : Math.Max(Math.Min(y1, y2), clipTop);
            double to = horizontal ? Math.Min(Math.Max(x1, x2), clipRight) : Math.Min(Math.Max(y1, y2), clipBottom);
            double low = horizontal ? clipTop : clipLeft, high = horizontal ? clipBottom : clipRight;
            // Coordinates that are not numbers fail these comparisons too.
            if (!(to - from >= MinimumRuleLength) || !(position >= low - thickness) || !(position <= high + thickness)) return;
            rules.Add(new Rule(horizontal, position, from, to, color, Math.Max(thickness, 0.1D)));
        }
    }

    /// <summary>Reads the layout of a table whose columns, texts and rules are given along and across its rows.</summary>
    internal static PdfLogicalTableLayout Create((double From, double To)[] columns, PdfLogicalTableCellText?[,] texts, List<Rule> rules,
        IReadOnlyList<PdfTaggedTableCellSpan>? taggedSpans, Func<int, int, bool> isFilled) {
        int rowCount = texts.GetLength(0), columnCount = columns.Length;
        var merged = new List<PdfLogicalTableMergedCell>();
        var taken = new bool[rowCount * columnCount];
        if (taggedSpans is not null) {
            foreach (PdfTaggedTableCellSpan span in taggedSpans) {
                if (span.Row + span.RowSpan > rowCount || span.Column + span.ColumnSpan > columnCount) continue;
                TryMerge(span.Row, span.Column, span.RowSpan, span.ColumnSpan, span.Row, span.Column, centered: null);
            }
        }
        bool reversed = columnCount > 1 && columns[0].From > columns[columnCount - 1].From;
        if (reversed) columns = Enumerable.Reverse(columns).ToArray();
        for (int column = 1; column < columnCount; column++) {
            if (columns[column].From <= columns[column - 1].From) return new PdfLogicalTableLayout(columnCount, texts, null, merged);
        }
        PdfLogicalTableCellText? Text(int row, int column) => texts[row, reversed ? columnCount - 1 - column : column];

        double[] x = FindColumnBoundaries(columns, Text, rowCount, rules);
        double[]? y = FindRowBoundaries(Text, rowCount, columnCount, x, rules);
        if (y is null) return new PdfLogicalTableLayout(columnCount, texts, null, merged);

        var uprightRules = new Rule[rowCount * (columnCount + 1)];
        var levelRules = new Rule[(rowCount + 1) * columnCount];
        Side[] uprights = Measure(rules, horizontal: false, x, y, rowCount, uprightRules);
        Side[] levels = Measure(rules, horizontal: true, x, y, rowCount, levelRules);
        FindMergedCells();
        FindGroupHeadings();

        var borders = new PdfLogicalTableCellBorders[rowCount * columnCount];
        for (int row = 0; row < rowCount; row++) {
            for (int column = 0; column < columnCount; column++) {
                int upright = row * (columnCount + 1) + column, level = row * columnCount + column;
                int own = reversed ? columnCount - 1 - column : column;
                bool filled = isFilled(row, own);
                PdfLogicalTableBorder left = Border(uprights[upright], uprightRules[upright]), right = Border(uprights[upright + 1], uprightRules[upright + 1]);
                borders[row * columnCount + own] = new PdfLogicalTableCellBorders(reversed ? right : left, Border(levels[level], levelRules[level]),
                    reversed ? left : right, Border(levels[level + columnCount], levelRules[level + columnCount]));

                // White rules show only on a fill.
                PdfLogicalTableBorder Border(Side side, Rule rule) =>
                    side != Side.Drawn || !filled && rule.Color is { R: >= 250, G: >= 250, B: >= 250 } ? default : new PdfLogicalTableBorder(rule.Color, rule.Width);
            }
        }
        return new PdfLogicalTableLayout(columnCount, texts, borders, merged);

        bool TryMerge(int row, int column, int rowSpan, int columnSpan, int textRow, int textColumn, bool? centered) {
            if (rowSpan * columnSpan < 2) return false;
            for (int r = row; r < row + rowSpan; r++) {
                for (int c = column; c < column + columnSpan; c++) if (taken[r * columnCount + c]) return false;
            }
            for (int r = row; r < row + rowSpan; r++) {
                for (int c = column; c < column + columnSpan; c++) taken[r * columnCount + c] = true;
            }
            merged.Add(new PdfLogicalTableMergedCell(row, column, rowSpan, columnSpan, textRow, textColumn, centered ?? columnSpan > 1 && row < MaximumHeaderRows));
            return true;
        }

        // Cells are merged where a rule other rows and columns have is left out between them.
        void FindMergedCells() {
            var parent = new int[rowCount * columnCount];
            for (int cell = 0; cell < parent.Length; cell++) parent[cell] = cell;
            for (int column = 1; column < columnCount; column++) {
                int drawn = 0;
                for (int row = 0; row < rowCount; row++) if (uprights[row * (columnCount + 1) + column] == Side.Drawn) drawn++;
                if (drawn == 0 || drawn * 3 < rowCount) continue;
                for (int row = 0; row < rowCount; row++) {
                    if (uprights[row * (columnCount + 1) + column] == Side.Open) Join(row * columnCount + column, row * columnCount + column - 1);
                }
            }
            for (int row = 1; row < rowCount; row++) {
                int drawn = 0;
                for (int column = 0; column < columnCount; column++) if (levels[row * columnCount + column] == Side.Drawn) drawn++;
                if (drawn == 0 || drawn * 3 < columnCount) continue;
                for (int column = 0; column < columnCount; column++) {
                    if (levels[row * columnCount + column] == Side.Open) Join(row * columnCount + column, (row - 1) * columnCount + column);
                }
            }
            var last = new int[parent.Length];
            var size = new int[parent.Length];
            var filledCells = new int[parent.Length];
            var textCell = new int[parent.Length];
            for (int cell = 0; cell < parent.Length; cell++) {
                int region = Find(cell);
                last[region] = cell;
                size[region]++;
                if (Text(cell / columnCount, cell % columnCount) is null) continue;
                filledCells[region]++;
                textCell[region] = cell;
            }
            for (int region = 0; region < parent.Length; region++) {
                if (size[region] < 2 || filledCells[region] > 1) continue;
                int top = region / columnCount, left = region % columnCount, bottom = last[region] / columnCount, right = last[region] % columnCount;
                if (right < left || (bottom - top + 1) * (right - left + 1) != size[region] || size[region] == parent.Length || !IsClosed(region, top, left, bottom, right)) continue;
                int text = filledCells[region] == 0 ? region : textCell[region];
                int textColumn = text % columnCount;
                bool centered = right > left && Text(text / columnCount, textColumn) is { } held &&
                    Math.Abs((held.Left + held.Right) - (x[left] + x[right + 1])) / 2D <= Math.Max(4D, (x[right + 1] - x[left]) * 0.06D);
                TryMerge(top, reversed ? columnCount - 1 - right : left, bottom - top + 1, right - left + 1,
                    text / columnCount, reversed ? columnCount - 1 - textColumn : textColumn, centered);
            }

            bool IsClosed(int region, int top, int left, int bottom, int right) {
                for (int row = top; row <= bottom; row++) {
                    for (int column = left; column <= right; column++) if (Find(row * columnCount + column) != region) return false;
                    if (left > 0 && uprights[row * (columnCount + 1) + left] != Side.Drawn ||
                        right + 1 < columnCount && uprights[row * (columnCount + 1) + right + 1] != Side.Drawn) return false;
                }
                for (int column = left; column <= right; column++) {
                    if (top > 0 && levels[top * columnCount + column] != Side.Drawn ||
                        bottom + 1 < rowCount && levels[(bottom + 1) * columnCount + column] != Side.Drawn) return false;
                }
                return true;
            }

            void Join(int first, int second) {
                first = Find(first);
                second = Find(second);
                if (first < second) parent[second] = first;
                else parent[first] = second;
            }

            int Find(int cell) {
                while (parent[cell] != cell) cell = parent[cell] = parent[parent[cell]];
                return cell;
            }
        }

        // Without rules between the columns a heading over several of them shows by the rule below it, or by headings that
        // stand over the middle of equal groups of columns.
        void FindGroupHeadings() {
            for (int row = 0; row + 1 < Math.Min(rowCount, MaximumHeaderRows); row++) {
                var headings = new List<int>();
                int below = 0;
                for (int column = 0; column < columnCount; column++) {
                    if (Text(row, column) is not null) headings.Add(column);
                    if (Text(row + 1, column) is not null) below++;
                }
                if (headings.Count == 0 || below <= headings.Count) continue;
                bool found = false;
                foreach (int heading in headings) {
                    PdfLogicalTableCellText text = Text(row, heading)!.Value;
                    double middle = (text.Left + text.Right) / 2D;
                    foreach (Rule rule in rules) {
                        if (!rule.Horizontal || rule.From > middle || rule.To < middle || Math.Abs(rule.Position - y[row + 1]) > BoundaryTolerance + 1D) continue;
                        int from = 0, to = columnCount - 1;
                        while (from < columnCount && (x[from] + x[from + 1]) / 2D < rule.From) from++;
                        while (to >= 0 && (x[to] + x[to + 1]) / 2D > rule.To) to--;
                        if (to <= from || to - from + 1 >= columnCount || from > heading || to < heading || !IsFree(row, from, to, heading)) continue;
                        // A rule over all columns with headings only parts the rows.
                        if (from == 0 || from == 1 && to == columnCount - 1 && headings.Count > 1) continue;
                        found |= Merge(row, from, to, heading);
                        break;
                    }
                }
                if (found) continue;
                // The columns that have a heading in the next row. Others, such as the labels, are named in this one.
                int start = 0, stop = columnCount;
                while (start < columnCount && Text(row + 1, start) is null) start++;
                if (start == 0 && (Text(row, 0) is not null || Text(row, 1) is null && columnCount % 2 == 1)) start = 1;
                while (stop > start && Text(row + 1, stop - 1) is null) stop--;
                headings.RemoveAll(column => column < start || column >= stop);
                int columnsBelow = stop - start;
                if (headings.Count < 2 || columnsBelow % headings.Count != 0 || columnsBelow == headings.Count) continue;
                int width = columnsBelow / headings.Count;
                bool fits = true;
                for (int index = 0; index < headings.Count && fits; index++) {
                    int from = start + index * width, to = from + width - 1;
                    fits = headings[index] >= from && headings[index] <= to && IsFree(row, from, to, headings[index]) &&
                        Text(row + 1, from) is not null && Text(row + 1, to) is not null && IsOverMiddle(row, headings[index], from, to);
                }
                for (int index = 0; index < headings.Count && fits; index++) Merge(row, start + index * width, start + (index + 1) * width - 1, headings[index]);
            }

            bool Merge(int row, int from, int to, int heading) => TryMerge(row, reversed ? columnCount - 1 - to : from, 1, to - from + 1,
                row, reversed ? columnCount - 1 - heading : heading, IsOverMiddle(row, heading, from, to));

            bool IsFree(int row, int from, int to, int heading) {
                for (int column = from; column <= to; column++) if (column != heading && Text(row, column) is not null) return false;
                return true;
            }

            bool IsOverMiddle(int row, int heading, int from, int to) {
                if (Text(row, heading) is not { } text) return false;
                double left = Text(row + 1, from)?.Left ?? columns[from].From, right = Text(row + 1, to)?.Right ?? columns[to].To;
                double middle = (text.Left + text.Right) / 2D, tolerance = Math.Max(5D, (x[to + 1] - x[from]) * 0.2D);
                return Math.Abs(middle - (left + right) / 2D) <= tolerance || Math.Abs(middle - (x[from] + x[to + 1]) / 2D) <= tolerance;
            }
        }
    }

    private static double[] FindColumnBoundaries((double From, double To)[] columns, Func<int, int, PdfLogicalTableCellText?> text, int rowCount, List<Rule> rules) {
        var x = new double[columns.Length + 1];
        double left = columns[0].From, right = columns[columns.Length - 1].To;
        for (int row = 0; row < rowCount; row++) {
            if (text(row, 0) is { } first) left = Math.Min(left, first.Left);
            if (text(row, columns.Length - 1) is { } last) right = Math.Max(right, last.Right);
        }
        // Without a frame the rules between the rows reach as far as the table does.
        double from = left, to = right;
        foreach (Rule rule in rules) {
            if (!rule.Horizontal || rule.To - rule.From < (right - left) / 2D || rule.From < left - 24D || rule.To > right + 24D) continue;
            from = Math.Min(from, rule.From);
            to = Math.Max(to, rule.To);
        }
        x[0] = Locate(left - 24D, left + 3D, from);
        x[columns.Length] = Locate(right - 3D, right + 24D, to);
        for (int column = 1; column < columns.Length; column++) {
            double a = Math.Min(columns[column - 1].To, columns[column].From), b = Math.Max(columns[column - 1].To, columns[column].From);
            x[column] = Locate(a - 3D, b + 3D, (columns[column - 1].To + columns[column].From) / 2D);
        }
        // Text that runs over its column can put boundaries out of order.
        for (int column = 1; column < x.Length; column++) x[column] = Math.Max(x[column], x[column - 1] + 0.1D);
        return x;

        double Locate(double low, double high, double otherwise) {
            double best = 0D, position = otherwise;
            foreach (Rule rule in rules) {
                if (rule.Horizontal || rule.Position < low || rule.Position > high || rule.To - rule.From <= best) continue;
                best = rule.To - rule.From;
                position = rule.Position;
            }
            return position;
        }
    }

    /// <summary>The heights between the rows from top to bottom, on a rule where there is one, or null where rows overlap.</summary>
    private static double[]? FindRowBoundaries(Func<int, int, PdfLogicalTableCellText?> text, int rowCount, int columnCount, double[] x, List<Rule> rules) {
        var first = new double[rowCount];
        var size = new double[rowCount];
        var filled = new List<int>(rowCount);
        for (int row = 0; row < rowCount; row++) {
            first[row] = double.MinValue;
            for (int column = 0; column < columnCount; column++) {
                if (text(row, column) is not { } cell) continue;
                if (cell.FirstLine > first[row]) first[row] = cell.FirstLine;
                size[row] = Math.Max(size[row], cell.FontSize);
            }
            if (first[row] > double.MinValue) filled.Add(row);
        }
        if (filled.Count == 0) return null;
        double left = x[0], right = x[x.Length - 1];
        Rule[] levels = rules.Where(rule => rule.Horizontal && rule.To > left && rule.From < right).OrderByDescending(static rule => rule.Position).ToArray();
        var y = new double[rowCount + 1];
        double height = size[filled[0]] * 1.5D;

        int top = filled[0];
        List<(double Position, double Length)> above = Clusters(first[top] + size[top] * 0.5D, first[top] + size[top] * 3D + 12D);
        y[top] = above.Count == 0 ? first[top] + size[top] : above[above.Count - 1].Position;
        for (int row = top - 1; row >= 0; row--) y[row] = y[row + 1] + height;
        for (int index = 0; index < filled.Count; index++) {
            int row = filled[index];
            bool end = index + 1 == filled.Count;
            int next = end ? rowCount : filled[index + 1];
            double last = double.MaxValue, lowest = double.MaxValue, beside = double.MinValue;
            for (int column = 0; column < columnCount; column++) {
                if (text(row, column) is not { } cell) continue;
                lowest = Math.Min(lowest, cell.LastLine);
                // The text of a cell over several rows stands between them, so columns with texts in both rows tell more.
                if (!end && text(next, column) is { } following) {
                    last = Math.Min(last, cell.LastLine);
                    beside = Math.Max(beside, following.FirstLine);
                }
            }
            if (last == double.MaxValue) (last, beside) = (lowest, end ? 0D : first[next]);
            if (end) {
                List<(double Position, double Length)> under = Clusters(last - size[row] * 2D - 12D, last + size[row] * 0.05D);
                y[row + 1] = under.Count == 0 ? last - size[row] * 0.4D : under[0].Position;
                for (int blank = row + 2; blank <= rowCount; blank++) y[blank] = blank - row - 1 < under.Count ? under[blank - row - 1].Position : y[blank - 1] - height;
                break;
            }
            double low = beside + size[next] * 0.4D, high = last + size[row] * 0.05D;
            if (low >= high) (low, high) = (first[next] + size[next] * 0.4D, lowest + size[row] * 0.05D);
            if (low >= high) low = high = (low + high) / 2D;
            List<(double Position, double Length)> between = Clusters(low, high);
            int boundaries = next - row;
            if (boundaries == 1) {
                double best = (right - left) * 0.05D, position = ((last - size[row] * 0.25D) + (beside + size[next] * 0.8D)) / 2D;
                foreach ((double candidate, double length) in between) {
                    if (length <= best) continue;
                    best = length;
                    position = candidate;
                }
                y[next] = position;
                continue;
            }
            between.RemoveAll(level => level.Length < (right - left) / 2D);
            for (int boundary = 0; boundary < boundaries; boundary++) {
                y[row + 1 + boundary] = between.Count == boundaries ? between[boundary].Position : high - (high - low) * (boundary + 1D) / (boundaries + 1D);
            }
        }
        for (int row = 0; row < rowCount; row++) if (!(y[row] > y[row + 1])) return null;
        return y;

        // The rules between two heights from top to bottom; those side by side are one.
        List<(double Position, double Length)> Clusters(double low, double high) {
            var found = new List<(double Position, double Length)>();
            int start = 0, end = levels.Length;
            while (start < end) {
                int middle = (start + end) / 2;
                if (levels[middle].Position > high) start = middle + 1;
                else end = middle;
            }
            for (int index = start; index < levels.Length && levels[index].Position >= low; index++) {
                double length = Math.Min(levels[index].To, right) - Math.Max(levels[index].From, left);
                if (found.Count > 0 && found[found.Count - 1].Position - levels[index].Position <= 1.5D) {
                    found[found.Count - 1] = (found[found.Count - 1].Position, found[found.Count - 1].Length + length);
                } else found.Add((levels[index].Position, length));
            }
            return found;
        }
    }

    // How much of each side the rules on its boundary cover, and the longest of them.
    private static Side[] Measure(List<Rule> rules, bool horizontal, double[] x, double[] y, int rowCount, Rule[] longest) {
        int columnCount = x.Length - 1;
        var covered = new double[longest.Length];
        var length = new double[longest.Length];
        // Heights run downwards; along both axes the boundaries are searched in ascending order.
        double[] down = y.Select(static value => -value).ToArray();
        double[] across = horizontal ? down : x, along = horizontal ? x : down;
        foreach (Rule rule in rules) {
            if (rule.Horizontal != horizontal) continue;
            double position = horizontal ? -rule.Position : rule.Position;
            double from = horizontal ? rule.From : -rule.To, to = horizontal ? rule.To : -rule.From;
            int boundary = Array.BinarySearch(across, position);
            if (boundary < 0) {
                boundary = ~boundary;
                if (boundary == across.Length || boundary > 0 && position - across[boundary - 1] < across[boundary] - position) boundary--;
            }
            if (Math.Abs(across[boundary] - position) > BoundaryTolerance) continue;
            int cell = Array.BinarySearch(along, from);
            if (cell < 0) cell = Math.Max(0, ~cell - 1);
            for (; cell + 1 < along.Length && along[cell] < to; cell++) {
                double overlap = Math.Min(to, along[cell + 1]) - Math.Max(from, along[cell]);
                if (overlap <= 0D) continue;
                int side = horizontal ? boundary * columnCount + cell : cell * (columnCount + 1) + boundary;
                covered[side] += overlap;
                if (overlap <= length[side]) continue;
                length[side] = overlap;
                longest[side] = rule;
            }
        }
        var sides = new Side[longest.Length];
        for (int side = 0; side < sides.Length; side++) {
            int cell = horizontal ? side % columnCount : side / (columnCount + 1);
            double full = along[cell + 1] - along[cell];
            sides[side] = covered[side] >= full * 0.6D ? Side.Drawn : covered[side] <= Math.Min(3D, full * 0.3D) ? Side.Open : Side.Broken;
        }
        return sides;
    }
}
