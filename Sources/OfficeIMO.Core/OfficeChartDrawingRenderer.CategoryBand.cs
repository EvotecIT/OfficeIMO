namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // The height of the plain category labels that the plot margins already include.
    private const double PlainLabelBand = 20D;
    // Space around the names of one category level beside their text.
    private const double LevelPadding = 7D;
    private const double VerticalLevelPadding = 9.98D;

    private enum DateLabelDirection { Horizontal, Slanted, Vertical }

    private sealed class DateLabels {
        internal DateLabels(IReadOnlyList<int> slots, IReadOnlyList<IReadOnlyList<string>> texts, DateLabelDirection direction, double height) {
            Slots = slots; Texts = texts; Direction = direction; Height = height;
        }
        internal IReadOnlyList<int> Slots { get; }
        internal IReadOnlyList<IReadOnlyList<string>> Texts { get; }
        internal DateLabelDirection Direction { get; }
        internal double Height { get; }
    }

    // Office labels every category that fits. A layout's own limit still applies.
    private static int GetCategoryLabelStride(int count, bool horizontalBars, OfficeChartLayout layout) {
        int limit = horizontalBars ? layout.MaxHorizontalCategoryAxisLabels : layout.MaxCategoryAxisLabels;
        bool unlimited = layout.PlotDetails?.OfficeAxisSteps == true &&
            limit == (horizontalBars ? OfficeChartLayout.Default.MaxHorizontalCategoryAxisLabels : OfficeChartLayout.Default.MaxCategoryAxisLabels);
        return unlimited ? 1 : Math.Max(1, (int)Math.Ceiling(count / (double)limit));
    }

    private static double GetLabelLineHeight(OfficeChartLayout layout) => layout.AxisLabelFontSize.ToPoints() * LabelLineHeight;

    private static OfficeChartCategoryLevels? GetCategoryLevels(OfficeChartSnapshot snapshot, OfficeChartLayout layout) =>
        layout.ShowCategoryAxis && layout.ShowCategoryAxisLabels ? layout.PlotDetails?.CategoryLevels : null;

    /// <summary>The room below the plot that nested names, date labels or a data table need beyond plain labels.</summary>
    private static double GetExtraCategoryBand(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double plotWidth) {
        if (IsScatterChart(snapshot.ChartType)) return 0D;
        double extra = GetExtraLabelBand(snapshot, layout, plotWidth);
        if (layout.PlotDetails?.DataTable != null) {
            double table = CreateDataTable(snapshot, layout, plotWidth).Height;
            extra = ReplacesCategoryLabels(snapshot, layout) ? table - PlainLabelBand : extra + table + DataTableGap;
        }
        return Math.Max(0D, extra);
    }

    /// <summary>The room that nested, long or date names need beyond plain labels, on either side of the plot.</summary>
    private static double GetExtraLabelBand(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double plotWidth) {
        double extra = 0D;
        bool labelsShown = layout.ShowCategoryAxis && layout.ShowCategoryAxisLabels;
        if (!IsBarChart(snapshot.ChartType) && !ReplacesCategoryLabels(snapshot, layout)) {
            if (labelsShown && layout.PlotDetails?.DateSlots != null)
                extra = CreateDateLabels(snapshot, layout, plotWidth).Height - GetLabelLineHeight(layout);
            else if (GetCategoryLevels(snapshot, layout) is { } levels)
                extra = levels.Joined ? levels.Outer.Count * GetLabelLineHeight(layout)
                    : GetLevelRows(snapshot, layout, levels, plotWidth).Sum(row => row.Height) - PlainLabelBand;
            else if (CreateNameLayout(snapshot, layout, plotWidth) is { } names) extra = names.Height - GetLabelLineHeight(layout);
        }
        return Math.Max(0D, extra);
    }

    private static DateLabels CreateDateLabels(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double plotWidth) {
        DateSlots dates = layout.PlotDetails!.DateSlots!;
        double fontSize = layout.AxisLabelFontSize.ToPoints();
        double lineHeight = GetLabelLineHeight(layout);
        double slotWidth = plotWidth / GetCategoryIntervals(snapshot, layout);
        List<int> slots = ThinLabels(dates, slotWidth, horizontalBars: false, layout);
        string[] labels = slots.Select(dates.GetLabel).ToArray();
        double distance = slots.Count < 2 ? plotWidth : Enumerable.Range(1, slots.Count - 1).Min(index => slots[index] - slots[index - 1]) * slotWidth;
        double available = distance - LabelGap * fontSize;
        double widest = labels.Max(label => MeasureAxisLabelWidth(label, layout));
        if (widest <= available || labels.All(label => label.Split(' ').All(word => MeasureAxisLabelWidth(word, layout) <= available))) {
            IReadOnlyList<string>[] lines = labels.Select(label => WrapLabel(label, available, layout, breakWords: false)).ToArray();
            return new DateLabels(slots, lines, DateLabelDirection.Horizontal, lines.Max(item => item.Count) * lineHeight);
        }
        IReadOnlyList<string>[] single = labels.Select(label => (IReadOnlyList<string>)new[] { label }).ToArray();
        return distance >= LeastSlantedLabelDistance * fontSize
            ? new DateLabels(slots, single, DateLabelDirection.Slanted, (widest + lineHeight) * Math.Sqrt(0.5D))
            : new DateLabels(slots, single, DateLabelDirection.Vertical, widest);
    }

    // A stored label step can be shorter than a line of text, and the layout can allow fewer labels.
    private static List<int> ThinLabels(DateSlots dates, double slotWidth, bool horizontalBars, OfficeChartLayout layout) {
        double fontSize = layout.AxisLabelFontSize.ToPoints();
        var result = new List<int>();
        foreach (int slot in dates.GetMajorSlots(slotWidth, fontSize).Where(slot => slot < dates.Count))
            if (result.Count == 0 || (slot - result[result.Count - 1]) * slotWidth >= fontSize * LabelLineHeight) result.Add(slot);
        int stride = GetCategoryLabelStride(result.Count, horizontalBars, layout);
        return stride == 1 ? result : result.Where((_, index) => index % stride == 0).ToList();
    }

    // A word that is broken may come closer to the borders of its cell.
    private static IReadOnlyList<string> WrapLabel(string text, double width, OfficeChartLayout layout, bool breakWords) =>
        WrapLabel(text, width, breakWords ? width + 0.3D * layout.AxisLabelFontSize.ToPoints() : null, line => MeasureAxisLabelWidth(line, layout));

    // Breaks a text at its spaces, and inside words that are longer than breakWidth when there is one.
    private static IReadOnlyList<string> WrapLabel(string text, double width, double? breakWidth, Func<string, double> measure) {
        if (measure(text) <= width) return new[] { text };
        var lines = new List<string>();
        string line = string.Empty;
        foreach (string word in text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            string joined = line.Length == 0 ? word : line + " " + word;
            if (measure(joined) <= width) { line = joined; continue; }
            if (line.Length > 0) lines.Add(line);
            line = word;
            while (breakWidth.HasValue && line.Length > 1 && lines.Count < 64 && measure(line) > breakWidth) {
                // The longest beginning that fits, but at least one character.
                int length = 1;
                for (int upper = line.Length - 1; length < upper;) {
                    int middle = (length + upper + 1) / 2;
                    if (measure(line.Substring(0, middle)) <= breakWidth) length = middle; else upper = middle - 1;
                }
                lines.Add(line.Substring(0, length));
                line = line.Substring(length);
            }
        }
        if (line.Length > 0) lines.Add(line);
        return lines.Count == 0 ? new[] { text } : lines;
    }

    private static void AddDateLabels(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double plotLeft, double plotWidth, double top,
        double plotTop, bool above, OfficeChartStyle style, OfficeChartLayout layout) {
        DateSlots dates = layout.PlotDetails!.DateSlots!;
        DateLabels labels = CreateDateLabels(snapshot, layout, plotWidth);
        bool onTickMarks = UsesTickMarkCategoryPoints(snapshot, layout);
        double slotWidth = plotWidth / GetCategoryIntervals(snapshot, layout);
        double lineHeight = GetLabelLineHeight(layout), boxHeight = GetAxisLabelBoxHeight(layout);
        // Labels start 7 points below the axis line, or end above the plot when they are placed high.
        double start = above ? plotTop - 13D + boxHeight - labels.Height : top;
        for (int index = 0; index < labels.Slots.Count; index++) {
            if (labels.Texts[index].All(line => line.Length == 0)) continue;
            int slot = layout.ReverseCategoryAxis ? dates.Count - 1 - labels.Slots[index] : labels.Slots[index];
            double x = plotLeft + slotWidth * (slot + (onTickMarks ? 0D : 0.5D));
            IReadOnlyList<string> lines = labels.Texts[index];
            double width = lines.Max(line => MeasureAxisLabelWidth(line, layout)) + 4D;
            if (labels.Direction == DateLabelDirection.Horizontal) {
                AddLabelLines(drawing, lines, x - width / 2D, start, width, style.MutedTextColor, style, layout);
            } else if (labels.Direction == DateLabelDirection.Vertical) {
                AddTurnedLabel(drawing, lines[0], x, start + (width - 4D) / 2D, width, -90D, style.MutedTextColor, style, layout);
            } else {
                // The end of the text sits just before its tick mark, directly below the axis.
                double half = (width - 4D) / 2D * Math.Sqrt(0.5D), corner = lineHeight / 2D * Math.Sqrt(0.5D);
                AddTurnedLabel(drawing, lines[0], x - 0.356D * layout.AxisLabelFontSize.ToPoints() - half, start + corner + half, width, -45D,
                    style.MutedTextColor, style, layout);
            }
        }
    }

    private static void AddVerticalDateLabels(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double plotTop, double plotHeight,
        double labelLeft, double labelWidth, OfficeAlignment alignment, OfficeChartStyle style, OfficeChartLayout layout) {
        DateSlots dates = layout.PlotDetails!.DateSlots!;
        bool onTickMarks = UsesTickMarkCategoryPoints(snapshot, layout);
        double slotHeight = plotHeight / GetCategoryIntervals(snapshot, layout), boxHeight = GetAxisLabelBoxHeight(layout);
        double fontSize = layout.AxisLabelFontSize.ToPoints();
        foreach (int source in ThinLabels(dates, slotHeight, horizontalBars: true, layout)) {
            string label = dates.GetLabel(source);
            if (label.Length == 0) continue;
            int slot = layout.ReverseCategoryAxis ? source : dates.Count - 1 - source;
            AddChartText(drawing, label, labelLeft, plotTop + slotHeight * (slot + (onTickMarks ? 0D : 0.5D)) - boxHeight / 2D,
                labelWidth, boxHeight, fontSize, style.MutedTextColor, alignment, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
        }
    }

    private static void AddLabelLines(OfficeDrawing drawing, IReadOnlyList<string> lines, double left, double top, double width,
        OfficeColor color, OfficeChartStyle style, OfficeChartLayout layout, OfficeAlignment alignment = OfficeAlignment.Center) {
        for (int line = 0; line < lines.Count; line++)
            AddChartText(drawing, lines[line], left, top + line * GetLabelLineHeight(layout), width, GetAxisLabelBoxHeight(layout),
                layout.AxisLabelFontSize.ToPoints(), color, alignment, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
    }

    // Turns a one-line label about its centre. The unturned box stays inside the drawing, as every exporter expects,
    // so the turn uses the point that carries the box onto the wanted centre.
    private static void AddTurnedLabel(OfficeDrawing drawing, string text, double centerX, double centerY, double width, double degrees,
        OfficeColor color, OfficeChartStyle style, OfficeChartLayout layout) {
        double height = GetAxisLabelBoxHeight(layout);
        AddTurnedText(drawing, text, centerX, centerY, width, height, degrees,
            new OfficeFontInfo(string.IsNullOrWhiteSpace(layout.AxisTextFontFamily) ? style.FontFamily : layout.AxisTextFontFamily!,
                layout.AxisLabelFontSize.ToPoints(), layout.AxisTextFontStyle ?? OfficeFontStyle.Regular), color);
    }

    private static void AddTurnedText(OfficeDrawing drawing, string text, double centerX, double centerY, double width, double height, double degrees,
        OfficeFontInfo font, OfficeColor color) {
        width = Math.Min(width, drawing.Width);
        if (string.IsNullOrWhiteSpace(text) || height > drawing.Height) return;
        double left = Math.Max(0D, Math.Min(drawing.Width - width, centerX - width / 2D));
        double top = Math.Max(0D, Math.Min(drawing.Height - height, centerY - height / 2D));
        double boxX = left + width / 2D, boxY = top + height / 2D;
        double angle = degrees * Math.PI / 180D, cos = Math.Cos(angle), sin = Math.Sin(angle);
        double x = centerX - (cos * boxX - sin * boxY), y = centerY - (sin * boxX + cos * boxY);
        double determinant = 2D - 2D * cos;
        // Without a turn there is no point that moves the box.
        if (determinant < 1E-9D) {
            AddLabelText(drawing, text, left, top, width, height, font, color, OfficeAlignment.Center, height);
            return;
        }
        AddLabelText(drawing, text, left, top, width, height, font, color, OfficeAlignment.Center, height, rotationDegrees: degrees,
            rotationCenterX: ((1D - cos) * x - sin * y) / determinant,
            rotationCenterY: (sin * x + (1D - cos) * y) / determinant);
    }

    /// <summary>One row of names below the plot, or one column beside it, with the slots that start each name.</summary>
    private sealed class LevelRow {
        internal LevelRow(IReadOnlyList<(int Start, int End, IReadOnlyList<string> Lines)> cells, double height) { Cells = cells; Height = height; }
        internal IReadOnlyList<(int Start, int End, IReadOnlyList<string> Lines)> Cells { get; }
        internal double Height { get; }
    }

    private static IEnumerable<(int Start, int End, string Name)> GetGroupSpans(IReadOnlyList<OfficeChartCategoryGroup> groups, int count) {
        if (groups.Count == 0 || groups[0].Start > 0) yield return (0, groups.Count == 0 ? count : groups[0].Start, string.Empty);
        for (int index = 0; index < groups.Count; index++)
            yield return (groups[index].Start, index + 1 < groups.Count ? groups[index + 1].Start : count, groups[index].Name);
    }

    // The innermost names first, each row as high as its longest wrapped name.
    private static IReadOnlyList<LevelRow> GetLevelRows(OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartCategoryLevels? levels,
        double plotWidth, double padding = LevelPadding, bool breakWords = false) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        double slot = plotWidth / Math.Max(1, categories.Count);
        var rows = new List<LevelRow> {
            CreateRow(categories.Select((name, index) => (index, index + 1, FormatCategoryAxisLabel(name, layout, index))))
        };
        if (levels is { Joined: false })
            foreach (IReadOnlyList<OfficeChartCategoryGroup> level in levels.Outer) rows.Add(CreateRow(GetGroupSpans(level, categories.Count)));
        return rows;

        LevelRow CreateRow(IEnumerable<(int Start, int End, string Name)> cells) {
            var wrapped = cells.Select(cell => (cell.Start, cell.End,
                WrapLabel(cell.Name, Math.Max(1D, slot * (cell.End - cell.Start) - LabelGap * layout.AxisLabelFontSize.ToPoints()), layout, breakWords))).ToArray();
            return new LevelRow(wrapped, wrapped.Select(cell => cell.Item3.Count).DefaultIfEmpty(1).Max() * GetLabelLineHeight(layout) + padding);
        }
    }

    private static void AddCategoryLevels(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double plotLeft, double plotWidth, double top,
        OfficeColor axisColor, double axisWidth, OfficeStrokeDashStyle axisDash, OfficeChartStyle style, OfficeChartLayout layout, bool above) {
        OfficeChartCategoryLevels levels = layout.PlotDetails!.CategoryLevels!;
        int count = snapshot.Data.Categories.Count;
        double slot = plotWidth / count;
        IReadOnlyList<LevelRow> rows = GetLevelRows(snapshot, layout, levels, plotWidth);
        for (int index = 0; index < rows.Count; index++) {
            LevelRow row = rows[index];
            if (above) top -= row.Height;
            // Names that stay wider than their slot are thinned out rather than drawn over each other.
            double widest = row.Cells.Max(cell => cell.Lines.Max(line => MeasureAxisLabelWidth(line, layout)) / (cell.End - cell.Start));
            int stride = index == 0 ? EnsureLabelStride(GetCategoryLabelStride(count, horizontalBars: false, layout), slot, widest) : 1;
            for (int position = 0; position < row.Cells.Count; position += stride) {
                (int start, int end, IReadOnlyList<string> lines) = row.Cells[position];
                (double left, double right) = GetSpan(start, end);
                double extra = (stride - 1) * slot / 2D;
                AddLabelLines(drawing, lines, left - extra, top + (row.Height - lines.Count * GetLabelLineHeight(layout)) / 2D -
                    (GetAxisLabelBoxHeight(layout) - GetLabelLineHeight(layout)) / 2D, right - left + 2D * extra, style.MutedTextColor, style, layout);
            }
            // The names nearest to the axis are separated where their groups change, or everywhere when the axis has tick marks.
            LevelRow separated = index == 0 && layout.HorizontalAxisMajorTickMark == OfficeChartAxisTickMark.None ? rows[1] : row;
            if (layout.ShowCategoryAxisLine)
                foreach (int boundary in separated.Cells.Select(cell => cell.Start).Concat(new[] { count }))
                    AddShape(drawing, OfficeShape.Line(0D, 0D, 0D, row.Height), GetSpan(boundary, boundary).Left, top, null, axisColor, axisWidth, axisDash);
            if (!above) top += row.Height;
        }

        (double Left, double Right) GetSpan(int start, int end) => layout.ReverseCategoryAxis
            ? (plotLeft + plotWidth - end * slot, plotLeft + plotWidth - start * slot)
            : (plotLeft + start * slot, plotLeft + end * slot);
    }

    private static double GetVerticalLevelWidth(OfficeChartLayout layout) => GetLabelLineHeight(layout) + VerticalLevelPadding;

    /// <summary>The room beside horizontal bars that the outer names need.</summary>
    private static double GetVerticalLevelBand(OfficeChartSnapshot snapshot, OfficeChartLayout layout) =>
        IsBarChart(snapshot.ChartType) && GetCategoryLevels(snapshot, layout) is { Joined: false } levels
            ? levels.Outer.Count * GetVerticalLevelWidth(layout) : 0D;

    private static void AddVerticalCategoryLevels(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double axisX, double innerWidth, double plotTop,
        double plotHeight, OfficeColor axisColor, double axisWidth, OfficeStrokeDashStyle axisDash, OfficeChartStyle style, OfficeChartLayout layout, bool rightSide) {
        OfficeChartCategoryLevels levels = layout.PlotDetails!.CategoryLevels!;
        int count = snapshot.Data.Categories.Count;
        double slot = plotHeight / count, band = GetVerticalLevelWidth(layout), side = rightSide ? 1D : -1D;
        double At(int boundary) => layout.ReverseCategoryAxis ? plotTop + boundary * slot : plotTop + plotHeight - boundary * slot;
        for (int index = 0; index < levels.Outer.Count; index++) {
            foreach ((int start, int end, string name) in GetGroupSpans(levels.Outer[index], count)) {
                double length = Math.Abs(At(end) - At(start));
                AddTurnedLabel(drawing, name, axisX + side * (innerWidth + (index + 0.5D) * band), (At(start) + At(end)) / 2D, length, -90D, style.MutedTextColor, style, layout);
                if (!layout.ShowCategoryAxisLine) continue;
                AddSeparator(start, index);
                if (end == count) AddSeparator(end, index);
            }
        }

        void AddSeparator(int boundary, int index) {
            double far = axisX + side * (innerWidth + (index + 1) * band), near = index == 0 ? axisX : far - side * band;
            AddShape(drawing, OfficeShape.Line(0D, 0D, Math.Abs(far - near), 0D), Math.Min(near, far), At(boundary), null, axisColor, axisWidth, axisDash);
        }
    }

    // Beside a horizontal bar the names of its groups follow on as many lines as its slot holds. As in Office, a label that is left out
    // takes the names of the groups that start there with it.
    private static IReadOnlyList<string> GetJoinedNames(string label, int category, OfficeChartCategoryLevels levels, double slot, OfficeChartLayout layout) {
        var lines = new List<string>();
        if (!string.IsNullOrWhiteSpace(label)) lines.Add(label);
        foreach (IReadOnlyList<OfficeChartCategoryGroup> level in levels.Outer)
            if (level.FirstOrDefault(group => group.Start == category) is { } first) lines.Add(first.Name);
        int room = (int)Math.Max(1D, Math.Floor(slot / GetLabelLineHeight(layout)));
        if (lines.Count > room) {
            lines.RemoveRange(room, lines.Count - room);
            lines[room - 1] += "\u2026";
        }
        return lines;
    }

    // Nested names that are not drawn as levels follow the first category of their group on lines of their own. Above the plot the last
    // of them stands on the line of the other labels. Returns how many names follow the label of a category.
    private static Dictionary<int, int> AddJoinedCategoryLevels(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double plotLeft, double plotWidth, double labelY,
        OfficeChartStyle style, OfficeChartLayout layout, bool above) {
        int count = snapshot.Data.Categories.Count;
        IReadOnlyList<IReadOnlyList<OfficeChartCategoryGroup>> outer = layout.PlotDetails!.CategoryLevels!.Outer;
        var following = new Dictionary<int, int>();
        for (int level = outer.Count - 1; level >= 0; level--) {
            foreach (OfficeChartCategoryGroup group in outer[level]) {
                following.TryGetValue(group.Start, out int below);
                double x = GetCartesianCategoryPointX(snapshot, plotLeft, plotWidth, group.Start, count, layout);
                double width = MeasureAxisLabelWidth(group.Name, layout) + 4D;
                AddLabelLines(drawing, new[] { group.Name }, x - width / 2D,
                    above ? labelY - below * GetLabelLineHeight(layout) : labelY + (level + 1) * GetLabelLineHeight(layout), width,
                    style.MutedTextColor, style, layout);
                following[group.Start] = below + 1;
            }
        }
        return following;
    }
}
