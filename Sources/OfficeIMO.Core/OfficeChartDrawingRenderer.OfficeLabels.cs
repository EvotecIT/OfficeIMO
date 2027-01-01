using System.Text;

namespace OfficeIMO.Drawing;

// Data labels of charts read from an Office file, placed as measured in PowerPoint's output.
public static partial class OfficeChartDrawingRenderer {
    // Office's label box is at most a fifth of the chart wide, and keeps its text 3 points from its sides and 1.5 points
    // from its top and bottom.
    private const double OfficeLabelWidthRatio = 0.2D;
    private const double OfficeLabelSideInset = 3D;
    private const double OfficeLabelTopInset = 1.5D;

    // The box stands this far from the end of a bar or from a marker.
    private const double OfficeLabelDistance = 3D;

    // A label beside a line without markers keeps the room of a small one.
    private const double OfficeLabelLeastMarkerRadius = 2.5D;

    // A radar label is centred this part of the radius beyond its point.
    private const double OfficeRadarLabelDistance = 0.2D;

    // A legend key stands before the box of a label, with this much room before and behind it.
    private const double OfficeLabelKeyLead = 6.5D;
    private const double OfficeLabelKeyGap = 2D;

    /// <summary>A piece of one line of a label, in one format.</summary>
    private readonly record struct OfficeLabelText(string Text, double Width, double FontSize, string FontFamily, OfficeFontStyle FontStyle, OfficeColor Color);

    /// <summary>One label with its text broken into lines. The box excludes the legend key before it.</summary>
    private sealed class OfficeLabel {
        internal OfficeLabel(OfficeChartLayout layout, OfficeChartStyle style, OfficeChartLabelSettings? settings, OfficeSeries series, OfficeChartType kind,
            OfficeColor pointColor, OfficeChartPointStyle? pointStyle, List<List<OfficeLabelText>> lines, double lineHeight) {
            Layout = layout; Style = style; Settings = settings; Series = series; Kind = kind; PointColor = pointColor; PointStyle = pointStyle;
            Lines = lines; LineHeight = lineHeight;
        }

        internal OfficeChartLayout Layout { get; }
        internal OfficeChartStyle Style { get; }
        internal OfficeChartLabelSettings? Settings { get; }
        internal OfficeSeries Series { get; }
        internal OfficeChartType Kind { get; }
        internal OfficeColor PointColor { get; }
        internal OfficeChartPointStyle? PointStyle { get; }
        internal List<List<OfficeLabelText>> Lines { get; }
        internal double LineHeight { get; }

        /// <summary>The width before the box that belongs to the legend key, and the width of the key itself.</summary>
        internal double KeyRoom { get; set; }
        internal double KeyWidth { get; set; }

        /// <summary>Whether a word is too long for a line.</summary>
        internal bool BreaksWords { get; set; }

        /// <summary>The size of the label with its key.</summary>
        internal double Width { get; set; }
        internal double Height { get; set; }

        internal bool Moved => Settings is { } settings && (settings.MovedRight != 0D || settings.MovedDown != 0D);
    }

    /// <summary>The own settings of a point's label or of all labels of its series; null when it follows the chart or the chart shows no labels.</summary>
    private static OfficeChartLabelSettings? GetLabelSettings(OfficeChartLayout layout, int seriesIndex, int pointIndex) =>
        !layout.ShowDataLabels || layout.DataLabelOverrides is not { } overrides ? null
            : overrides.TryGetValue((seriesIndex, pointIndex), out OfficeChartLabelSettings? point) ? point
            : overrides.TryGetValue((seriesIndex, null), out OfficeChartLabelSettings? series) ? series : null;

    /// <summary>Whether a point shows anything in its label.</summary>
    private static bool HasOfficeLabel(OfficeChartLayout layout, int seriesIndex, int pointIndex) {
        if (!ShouldShowDataLabel(layout, seriesIndex, pointIndex)) return false;
        OfficeChartLabelSettings? settings = GetLabelSettings(layout, seriesIndex, pointIndex);
        OfficeChartLayout own = settings?.ApplyTo(layout) ?? layout;
        return settings?.Text != null || settings?.ShowCellText == true || own.ShowDataLabelValues || own.ShowDataLabelPercentages ||
            own.ShowDataLabelCategoryNames || own.ShowDataLabelSeriesNames || own.ShowDataLabelBubbleSizes || own.ShowDataLabelLegendKeys;
    }

    /// <summary>Builds the label of a point with its own settings; null when it has none or does not fit the chart.</summary>
    /// <param name="drawing">The drawing, as large as the chart.</param>
    /// <param name="snapshot">The chart.</param>
    /// <param name="chartLayout">The layout of the chart.</param>
    /// <param name="chartStyle">The style of the chart.</param>
    /// <param name="series">The point's series.</param>
    /// <param name="seriesIndex">The place of the series in the chart data.</param>
    /// <param name="pointIndex">The place of the point in its series.</param>
    /// <param name="category">The name of its category, or its formatted X value.</param>
    /// <param name="pointColor">The colour of the point, for a legend key.</param>
    /// <param name="kind">The kind of the series, which decides how a legend key looks.</param>
    /// <param name="ratio">The share of a slice.</param>
    /// <param name="maximumTextWidth">The width at which text breaks, when it is less than usual.</param>
    /// <param name="value">The value of a slice that stands for several points.</param>
    /// <param name="labelIndex">The number that the settings of single labels use, when it is not that of the point.</param>
    private static OfficeLabel? CreateOfficeLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout chartLayout, OfficeChartStyle chartStyle,
        OfficeSeries series, int seriesIndex, int pointIndex, string category, OfficeColor pointColor, OfficeChartType kind, double? ratio = null,
        double? maximumTextWidth = null, double? value = null, int? labelIndex = null) {
        if (!ShouldShowDataLabel(chartLayout, seriesIndex, labelIndex ?? pointIndex)) return null;
        OfficeChartLabelSettings? settings = GetLabelSettings(chartLayout, seriesIndex, labelIndex ?? pointIndex);
        OfficeChartLayout layout = settings?.ApplyTo(chartLayout) ?? chartLayout;
        OfficeChartStyle style = settings?.ApplyTo(chartStyle) ?? chartStyle;
        List<OfficeLabelText>? text = GetOfficeLabelText(layout, style, settings, series, pointIndex, category, ratio, value ?? series.Values[pointIndex]);
        if (text == null) {
            ReportRenderApproximation(snapshot.Name, "A data label too large for the chart was omitted. The data point is still drawn.");
            return null;
        }
        bool blank = text.All(run => string.IsNullOrWhiteSpace(run.Text));
        // Office draws no legend key alone in a bubble chart.
        if (blank && (!layout.ShowDataLabelLegendKeys || kind == OfficeChartType.Bubble)) return null;

        double fontSize = blank ? layout.DataLabelFontSize.ToPoints() : text.Max(run => run.FontSize);
        double available = maximumTextWidth ?? Math.Max(4D * fontSize, drawing.Width * OfficeLabelWidthRatio - 2D * OfficeLabelSideInset);
        double? boxWidth = settings?.Width * drawing.Width, boxHeight = settings?.Height * drawing.Height;
        if (boxWidth.HasValue) available = Math.Max(1D, boxWidth.Value - 2D * OfficeLabelSideInset);
        bool breaksWords = false;
        List<List<OfficeLabelText>> lines = blank ? new List<List<OfficeLabelText>>() : BreakOfficeLabelText(text, available, out breaksWords);
        double lineHeight = fontSize * LabelLineHeight;
        if (boxHeight.HasValue) CutOfficeLabelLines(lines, Math.Max(1, (int)Math.Floor((boxHeight.Value - 2D * OfficeLabelTopInset) / lineHeight + 0.01D)), available);

        var label = new OfficeLabel(layout, style, settings, series, kind, pointColor, GetPointStyle(series, pointIndex), lines, lineHeight) { BreaksWords = breaksWords };
        if (layout.ShowDataLabelLegendKeys) {
            label.KeyWidth = (HasLineKey(kind) ? LineKeyWidth : SeriesKeySize) * fontSize;
            label.KeyRoom = OfficeLabelKeyLead + label.KeyWidth + OfficeLabelKeyGap;
        }
        label.Width = label.KeyRoom + (boxWidth ?? lines.Select(GetOfficeLineWidth).DefaultIfEmpty(0D).Max() + 2D * OfficeLabelSideInset);
        label.Height = boxHeight ?? Math.Max(1, lines.Count) * lineHeight + 2D * OfficeLabelTopInset;
        if (label.Width > drawing.Width || label.Height > drawing.Height) {
            ReportRenderApproximation(snapshot.Name, "Data labels that do not fit the chart are left out.");
            return null;
        }
        return label;
    }

    private static string FormatOfficeLabelCategory(OfficeChartLayout layout, string category, OfficeSeries series, int pointIndex) =>
        series.XValues != null ? category : FormatCategory(category, layout.PlotDetails?.CategoryFormats?[pointIndex], layout);

    private static double GetOfficeLineWidth(List<OfficeLabelText> line) => line.Sum(run => run.Width);

    private static List<OfficeLabelText>? GetOfficeLabelText(OfficeChartLayout layout, OfficeChartStyle style, OfficeChartLabelSettings? settings,
        OfficeSeries series, int pointIndex, string category, double? ratio, double value) {
        double fontSize = layout.DataLabelFontSize.ToPoints();
        string fontFamily = string.IsNullOrWhiteSpace(layout.DataLabelFontFamily) ? style.FontFamily : layout.DataLabelFontFamily!;
        OfficeFontStyle fontStyle = layout.DataLabelFontStyle ?? OfficeFontStyle.Regular;
        OfficeColor color = GetDataLabelTextColor(style, style.TextColor);
        value = GetSourceSeriesValue(series, pointIndex, value);
        string? cellText = null;
        bool hasCellText = settings?.CellTexts?.TryGetValue(pointIndex, out cellText) == true;
        if (settings?.Text is { } typed) {
            if (typed.Count > 1024) return null;
            int remainingCharacters = 4096;
            var texts = new List<OfficeLabelText>();
            var alike = new StringBuilder();
            OfficeLabelText look = default;
            foreach (OfficeChartLabelRun run in typed) {
                string resolved = Resolve(run);
                if ((remainingCharacters -= resolved.Length) < 0)
                    return null;
                var text = new OfficeLabelText(resolved.Replace("\r\n", "\n").Replace('\r', '\n'), 0D, run.FontSize ?? fontSize,
                    string.IsNullOrWhiteSpace(run.FontFamily) ? fontFamily : run.FontFamily!, run.FontStyle ?? fontStyle, run.Color ?? color);
                // Runs that look alike are drawn as one text.
                if (text.Text.Length == 0) continue;
                if (look != text with { Text = string.Empty }) {
                    AddAlike();
                    look = text with { Text = string.Empty };
                }
                alike.Append(text.Text);
            }
            AddAlike();
            return texts;

            void AddAlike() {
                if (alike.Length > 0) texts.Add(look with { Text = alike.ToString() });
                alike.Clear();
            }
        }

        var parts = new List<string>(6);
        // An empty cell leaves its place, so the separator behind it stays.
        if (settings?.ShowCellText == true) parts.Add(cellText ?? string.Empty);
        if (layout.ShowDataLabelSeriesNames && !string.IsNullOrWhiteSpace(series.Name)) parts.Add(series.Name);
        if (layout.ShowDataLabelCategoryNames && !string.IsNullOrWhiteSpace(category)) parts.Add(category);
        if (layout.ShowDataLabelValues) parts.Add(FormatSourceLabelValue(layout, series, value, pointIndex));
        if (layout.ShowDataLabelBubbleSizes && GetSize() is string size) parts.Add(size);
        if (layout.ShowDataLabelPercentages && ratio.HasValue) parts.Add(GetPercentage());
        if (parts.Sum(part => (long)part.Length) + Math.Max(0, parts.Count - 1) * (long)(layout.DataLabelSeparator?.Length ?? 0) > 4096) return null;
        return new List<OfficeLabelText> {
            new(string.Join(layout.DataLabelSeparator, parts).Replace("\r\n", "\n").Replace('\r', '\n'), 0D, fontSize, fontFamily, fontStyle, color)
        };

        string? GetSize() => series.BubbleSizes == null || pointIndex >= series.BubbleSizes.Count ? null
            : FormatAxisValue(series.BubbleSizes[pointIndex], layout, percentDefault: false,
                layout.DataLabelNumberFormat ?? series.LineDetails?.SizeFormats?[pointIndex] ?? "General");

        string GetPercentage() => FormatDataLabelPercent(ratio.GetValueOrDefault(), layout.DataLabelNumberFormat ?? (IsOfficeChart(layout) ? "0%" : null));

        string Resolve(OfficeChartLabelRun run) => run.Field switch {
            OfficeChartLabelField.Value => FormatSourceLabelValue(layout with { ShowDataLabelPercentages = false }, series, value, pointIndex),
            OfficeChartLabelField.XValue or OfficeChartLabelField.Category => category,
            OfficeChartLabelField.Series => series.Name,
            OfficeChartLabelField.Percentage => ratio.HasValue ? GetPercentage() : run.Text,
            OfficeChartLabelField.BubbleSize => GetSize() ?? run.Text,
            OfficeChartLabelField.CellText => hasCellText ? cellText ?? string.Empty : settings.CellTexts == null ? run.Text : string.Empty,
            _ => run.Text
        };
    }

    /// <summary>Breaks the text at its line breaks and, where a line is too long, at its spaces or inside a long word.</summary>
    private static List<List<OfficeLabelText>> BreakOfficeLabelText(List<OfficeLabelText> runs, double available, out bool breaksWords) {
        string text = string.Concat(runs.Select(run => run.Text));
        var starts = new int[runs.Count];
        for (int index = 1; index < runs.Count; index++) starts[index] = starts[index - 1] + runs[index - 1].Text.Length;
        var lines = new List<List<OfficeLabelText>>();
        bool broken = false;
        for (int from = 0; from <= text.Length && lines.Count < 256;) {
            int to = text.IndexOf('\n', from);
            if (to < 0) to = text.Length;
            AddWrapped(from, to);
            from = to + 1;
        }
        breaksWords = broken;
        return lines;

        List<OfficeLabelText> Slice(int from, int to) {
            var line = new List<OfficeLabelText>();
            for (int index = 0; index < runs.Count; index++) {
                int start = Math.Max(from, starts[index]), end = Math.Min(to, starts[index] + runs[index].Text.Length);
                if (start >= end) continue;
                string part = text.Substring(start, end - start);
                line.Add(runs[index] with { Text = part, Width = MeasureChartTextWidth(part, runs[index].FontFamily, runs[index].FontSize, runs[index].FontStyle) });
            }
            return line;
        }

        double Measure(int from, int to) => GetOfficeLineWidth(Slice(from, to));

        void AddWrapped(int from, int to) {
            while (from < to && lines.Count < 256) {
                if (Measure(from, to) <= available) break;
                int end = from;
                // The last space before which the line fits.
                for (int space = text.IndexOf(' ', from, to - from); space >= 0; space = space + 1 < to ? text.IndexOf(' ', space + 1, to - space - 1) : -1) {
                    if (space > from && Measure(from, space) > available) break;
                    end = space;
                }
                if (end == from) {
                    // A word that is too long breaks behind the last letter that fits, but keeps at least one.
                    int word = text.IndexOf(' ', from, to - from);
                    if (word == from) { from++; continue; }
                    if (word < 0) word = to;
                    broken = true;
                    end = from + 1;
                    for (int upper = word; end < upper;) {
                        int middle = (end + upper + 1) / 2;
                        if (Measure(from, middle) <= available) end = middle; else upper = middle - 1;
                    }
                    // The two halves of a character stay together, also when only one of them fits.
                    if (SplitsCharacter(text, end)) end = end - 1 > from ? end - 1 : end + 1;
                }
                lines.Add(Slice(from, end));
                from = end < to && text[end] == ' ' ? end + 1 : end;
                if (from >= to) return;
            }
            lines.Add(Slice(from, to));
        }
    }

    private static bool SplitsCharacter(string text, int index) =>
        index > 0 && index < text.Length && char.IsHighSurrogate(text[index - 1]) && char.IsLowSurrogate(text[index]);

    // Office ends the text of a label that is too small for it with an ellipsis.
    private static void CutOfficeLabelLines(List<List<OfficeLabelText>> lines, int count, double available) {
        if (lines.Count <= count) return;
        List<OfficeLabelText> last = lines[count - 1], next = lines.Skip(count).FirstOrDefault(line => line.Count > 0) ?? last;
        lines.RemoveRange(count, lines.Count - count);
        // An empty line shows the ellipsis in the look of the text that is left out.
        if (last.Count == 0 && next.Count > 0) last.Add(next[0] with { Text = string.Empty, Width = 0D });
        double before = GetOfficeLineWidth(last);
        for (int index = last.Count - 1; index >= 0; index--) {
            OfficeLabelText run = last[index];
            before -= run.Width;
            string text = run.Text;
            double width;
            // At least one character of the line stays. A run without room for any of its characters goes, and the one before it is cut.
            while ((width = MeasureChartTextWidth(text + "…", run.FontFamily, run.FontSize, run.FontStyle)) + before > available && text.Length > (SplitsCharacter(text, 1) ? 2 : 1))
                text = text.Substring(0, text.Length - (SplitsCharacter(text, text.Length - 1) ? 2 : 1));
            if (width + before > available && index > 0) {
                last.RemoveAt(index);
                continue;
            }
            last[index] = run with { Text = text + "…", Width = width };
            return;
        }
    }

    /// <summary>Moves a label by its stored distance, keeps it inside the chart and draws it with its leader line.</summary>
    /// <param name="drawing">The drawing, as large as the chart.</param>
    /// <param name="label">The label.</param>
    /// <param name="left">The left edge of its automatic place.</param>
    /// <param name="top">The top edge of its automatic place.</param>
    /// <param name="anchor">Where a leader line starts.</param>
    /// <param name="bar">The bar of the label. No leader line leads to a label on it.</param>
    private static void PlaceOfficeLabel(OfficeDrawing drawing, OfficeLabel label, double left, double top, OfficePoint anchor, ChartPlotBounds? bar = null) {
        MoveOfficeLabel(drawing, label, ref left, ref top);
        if (label.Moved) {
            bool onBar = bar is { } shape && left < shape.Left + shape.Width && left + label.Width > shape.Left && top < shape.Top + shape.Height && top + label.Height > shape.Top;
            if (label.Layout.ShowDataLabelLeaderLines && !onBar) AddStraightLeaderLine(drawing, label, left, top, anchor);
        } else if (label.Layout.PreventLabelOverlap) {
            top = AvoidDataLabelCollision(drawing, left, top, label.Width, label.Height);
        }
        DrawOfficeLabel(drawing, label, left, top);
    }

    private static void MoveOfficeLabel(OfficeDrawing drawing, OfficeLabel label, ref double left, ref double top) {
        if (label.Settings != null) {
            left += label.Settings.MovedRight * drawing.Width;
            top += label.Settings.MovedDown * drawing.Height;
        }
        left = FitDataLabelX(drawing, left, label.Width);
        top = FitDataLabelY(drawing, top, label.Height);
    }

    // From a bar or point to the middle of the label's nearest side.
    private static void AddStraightLeaderLine(OfficeDrawing drawing, OfficeLabel label, double left, double top, OfficePoint anchor) {
        double right = left + label.Width, bottom = top + label.Height;
        double beside = Math.Max(left - anchor.X, anchor.X - right), above = Math.Max(top - anchor.Y, anchor.Y - bottom);
        if (beside <= 0D && above <= 0D) return;
        AddLeaderLine(drawing, label, anchor, beside >= above
            ? new OfficePoint(anchor.X < left ? left : right, top + label.Height / 2D)
            : new OfficePoint(left + label.Width / 2D, anchor.Y < top ? top : bottom));
    }

    private static void AddLeaderLine(OfficeDrawing drawing, OfficeLabel label, params OfficePoint[] points) =>
        AddPointLine(drawing, points, label.Settings?.LeaderLine?.Color ?? label.Style.TextColor, label.Settings?.LeaderLine?.Width ?? 1D,
            label.Settings?.LeaderLine?.Dash ?? OfficeStrokeDashStyle.Solid);

    private static void DrawOfficeLabel(OfficeDrawing drawing, OfficeLabel label, double left, double top) {
        double boxLeft = left + label.KeyRoom, boxWidth = label.Width - label.KeyRoom;
        AddDataLabelBox(drawing, label.Style, boxLeft, top, boxWidth, label.Height);
        if (label.KeyRoom > 0D) AddOfficeLabelKey(drawing, label, left + OfficeLabelKeyLead, top + label.Height / 2D);
        double lineTop = top + (label.Height - label.Lines.Count * label.LineHeight) / 2D;
        foreach (List<OfficeLabelText> line in label.Lines) {
            if (line.Count == 1) {
                // A line stays beside its key even where the drawn font is narrower than the measured one.
                Draw(line[0], boxLeft + OfficeLabelSideInset, boxWidth - 2D * OfficeLabelSideInset,
                    label.KeyRoom > 0D && label.Lines.Count == 1 ? OfficeAlignment.Left : OfficeAlignment.Center);
            } else {
                double largest = line.Select(run => run.FontSize).DefaultIfEmpty(0D).Max(), x = boxLeft + (boxWidth - GetOfficeLineWidth(line)) / 2D;
                foreach (OfficeLabelText run in line) {
                    // Texts of different sizes stand on one line.
                    Draw(run, x, run.Width, OfficeAlignment.Left, 0.34D * (largest - run.FontSize));
                    x += run.Width;
                }
            }
            lineTop += label.LineHeight;
        }

        void Draw(OfficeLabelText run, double x, double width, OfficeAlignment alignment, double lower = 0D) =>
            AddChartText(drawing, run.Text, x, lineTop + lower, width, label.LineHeight, run.FontSize, run.Color, alignment, label.Style, run.FontFamily, run.FontStyle);
    }

    private static void AddOfficeLabelKey(OfficeDrawing drawing, OfficeLabel label, double x, double centerY) {
        double fontSize = label.KeyWidth / (HasLineKey(label.Kind) ? LineKeyWidth : SeriesKeySize);
        if (HasLineKey(label.Kind)) AddSeriesKey(drawing, label.Kind, label.Series, label.PointColor, x, centerY, fontSize, lineKeys: true);
        else if (label.Kind == OfficeChartType.Bubble) AddBubbleKey(drawing, x, centerY, label.KeyWidth, label.PointColor, label.PointStyle);
        else AddStyledPointShape(drawing, OfficeShape.Rectangle(label.KeyWidth, label.KeyWidth), x, centerY - label.KeyWidth / 2D, label.PointColor, label.PointStyle?.WithoutShadow(), null, 0D);
    }

    /// <summary>Draws the label of a bar: at its end unless another place is stored, and in the middle of a stacked bar.</summary>
    private static void AddOfficeBarLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartStyle style, string category,
        OfficeSeries series, OfficeColor pointColor, double left, double top, double width, double height, int seriesIndex, int pointIndex, bool horizontal, bool forward, bool stacked) {
        if (CreateOfficeLabel(drawing, snapshot, layout, style, series, seriesIndex, pointIndex, FormatOfficeLabelCategory(layout, category, series, pointIndex), pointColor, OfficeChartType.ColumnClustered) is not { } label) return;
        if (layout.PlotDetails?.FitsLabelsInBars == true && label.Width - 2D * OfficeLabelSideInset > width) return;
        OfficeChartDataLabelPosition position = label.Layout.DataLabelPosition;
        if (position == OfficeChartDataLabelPosition.BestFit) position = stacked ? OfficeChartDataLabelPosition.Center : OfficeChartDataLabelPosition.OutsideEnd;
        // Along the bar, with its end first.
        double end = horizontal ? forward ? left + width : left : forward ? top : top + height;
        double start = horizontal ? forward ? left : left + width : forward ? top + height : top;
        double size = horizontal ? label.Width : label.Height;
        double outward = horizontal == forward ? 1D : -1D;
        double center = position switch {
            OfficeChartDataLabelPosition.Center => (start + end) / 2D,
            OfficeChartDataLabelPosition.InsideEnd => end - outward * (OfficeLabelDistance + size / 2D),
            OfficeChartDataLabelPosition.InsideBase => start + outward * (OfficeLabelDistance + size / 2D),
            _ => end + outward * (OfficeLabelDistance + size / 2D)
        };
        double middle = horizontal ? top + height / 2D : left + width / 2D;
        PlaceOfficeLabel(drawing, label, (horizontal ? center : middle) - label.Width / 2D, (horizontal ? middle : center) - label.Height / 2D,
            horizontal ? new OfficePoint(end, middle) : new OfficePoint(middle, end), new ChartPlotBounds(left, top, width, height));
    }

    /// <summary>Draws the label of a line or scatter point: to its right unless another side is stored.</summary>
    private static void AddOfficePointLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartStyle style, string category,
        OfficeSeries series, OfficeColor pointColor, OfficePoint point, int seriesIndex, int pointIndex, OfficeChartType kind, double fallbackMarker) {
        if (CreateOfficeLabel(drawing, snapshot, layout, style, series, seriesIndex, pointIndex, FormatOfficeLabelCategory(layout, category, series, pointIndex), pointColor, kind) is not { } label) return;
        bool marked = layout.ShowMarkers && series.ShowMarkers && series.MarkerShape != OfficeChartMarkerShape.None;
        PlaceBesidePoint(drawing, label, point, OfficeLabelDistance + (marked ? GetMarkerDiameter(series, fallbackMarker) / 2D : OfficeLabelLeastMarkerRadius),
            label.Layout.DataLabelPosition);
    }

    private static void PlaceBesidePoint(OfficeDrawing drawing, OfficeLabel label, OfficePoint point, double distance, OfficeChartDataLabelPosition position) =>
        PlaceOfficeLabel(drawing, label,
            position switch {
                OfficeChartDataLabelPosition.Left => point.X - distance - label.Width,
                OfficeChartDataLabelPosition.Center or OfficeChartDataLabelPosition.Top or OfficeChartDataLabelPosition.Bottom => point.X - label.Width / 2D,
                _ => point.X + distance
            },
            position switch {
                OfficeChartDataLabelPosition.Top => point.Y - distance - label.Height,
                OfficeChartDataLabelPosition.Bottom => point.Y + distance,
                _ => point.Y - label.Height / 2D
            }, point);

    /// <summary>Draws the label of an area, halfway up at its category.</summary>
    private static void AddOfficeAreaLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartStyle style, string category,
        OfficeSeries series, OfficeColor color, OfficePoint point, double baseY, int seriesIndex, int pointIndex) {
        if (CreateOfficeLabel(drawing, snapshot, layout, style, series, seriesIndex, pointIndex, FormatOfficeLabelCategory(layout, category, series, pointIndex), color, OfficeChartType.Area) is not { } label) return;
        double middle = (point.Y + baseY) / 2D;
        PlaceOfficeLabel(drawing, label, point.X - label.Width / 2D, middle - label.Height / 2D, new OfficePoint(point.X, middle));
    }

    /// <summary>Draws the label of a radar point, further out from the centre of the web.</summary>
    private static void AddOfficeRadarLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartStyle style, string category,
        OfficeSeries series, OfficeColor color, OfficePoint point, double angle, double radius, int seriesIndex, int pointIndex) {
        OfficeChartType kind = layout.FillRadarSeries ? OfficeChartType.Area : OfficeChartType.Radar;
        if (CreateOfficeLabel(drawing, snapshot, layout, style, series, seriesIndex, pointIndex, FormatOfficeLabelCategory(layout, category, series, pointIndex), color, kind) is not { } label) return;
        double distance = radius * OfficeRadarLabelDistance;
        PlaceOfficeLabel(drawing, label, point.X + Math.Cos(angle) * distance - label.Width / 2D, point.Y + Math.Sin(angle) * distance - label.Height / 2D, point);
    }
}
