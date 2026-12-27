using static OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartTextReader;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

internal static partial class OfficeOpenXmlChartSeriesReader {
    internal sealed class LabelLayout {
        internal bool Values, Categories, SeriesNames, Percentages, LeaderLines;
        /// <summary>Bubble sizes outside bubble charts, which are left out; checked once every override has applied.</summary>
        internal bool BubbleSizes;
        /// <summary>Sizes in the labels of a bubble chart, which are drawn.</summary>
        internal bool Sizes;
        internal bool Keys;
        /// <summary>Whether a legend key alone makes a label, which it does not in a bubble chart.</summary>
        internal bool KeysAlone;
        /// <summary>Whether the labels show the text of cells, and those texts by drawn point where the series stores them.</summary>
        internal bool RangeText;
        internal IReadOnlyDictionary<int, string>? CellTexts;
        internal double? FontSize;
        internal string? FontFamily;
        internal OfficeFontStyle? FontStyle;
        internal OfficeColor? TextColor;
        /// <summary>The box of a label.</summary>
        internal OfficeColor? Fill, Border;
        internal double? BorderWidth;
        internal OfficeStrokeDashStyle? BorderDash;
        /// <summary>The text typed into a label, with its fields.</summary>
        internal IReadOnlyList<OfficeChartLabelRun>? Text;
        /// <summary>How far a label is moved, as parts of the chart's size.</summary>
        internal double MovedRight, MovedDown;
        /// <summary>The own size of a label, as parts of the chart's size.</summary>
        internal double? Width, Height;
        internal OfficeChartLeaderLine? LeaderLine;
        internal bool ShowsCellText => RangeText && CellTexts != null;
        internal bool Visible => Values || Categories || SeriesNames || Percentages || Sizes || Keys && KeysAlone || ShowsCellText ||
            Text != null && Text.Any(run => run.Field != OfficeChartLabelField.None || !string.IsNullOrWhiteSpace(run.Text));
        internal string? Separator;
        /// <summary>The number format of the values or percentages; null follows the plotted cells.</summary>
        internal string? NumberFormat;
        internal OfficeChartDataLabelPosition Position;
        /// <summary>Series (by native <c>c:idx</c>) whose labels are drawn; null draws every series' labels.</summary>
        internal HashSet<uint>? LabeledSeries;
        /// <summary>Points (by native series <c>c:idx</c>) whose own label is deleted.</summary>
        internal Dictionary<uint, HashSet<int>>? HiddenPoints;
        /// <summary>Points (by native series <c>c:idx</c>) labelled although their series is not.</summary>
        internal Dictionary<uint, HashSet<int>>? LabeledPoints;
        /// <summary>Labels (by native series <c>c:idx</c> and point, null for the whole series) with other settings than these.</summary>
        internal Dictionary<(uint Series, int? Point), LabelLayout>? Overrides;
        internal bool SameAs(LabelLayout other) => Values == other.Values && Categories == other.Categories &&
            SeriesNames == other.SeriesNames && Percentages == other.Percentages && Sizes == other.Sizes && Separator == other.Separator &&
            NumberFormat == other.NumberFormat && Position == other.Position &&
            LeaderLines == other.LeaderLines && FontSize == other.FontSize &&
            string.Equals(FontFamily, other.FontFamily, StringComparison.OrdinalIgnoreCase) &&
            FontStyle == other.FontStyle && Nullable.Equals(TextColor, other.TextColor) &&
            Keys == other.Keys && Nullable.Equals(Fill, other.Fill) && Nullable.Equals(Border, other.Border) &&
            BorderWidth == other.BorderWidth && BorderDash == other.BorderDash &&
            ReferenceEquals(Text, other.Text) && MovedRight == other.MovedRight && MovedDown == other.MovedDown &&
            Width == other.Width && Height == other.Height && Equals(LeaderLine, other.LeaderLine) &&
            ShowsCellText == other.ShowsCellText && ReferenceEquals(CellTexts, other.CellTexts);

        /// <summary>Whether the layout of the whole chart has no place for one of these settings.</summary>
        internal bool NeedsOverride => ShowsCellText || LeaderLine != null;

        internal LabelLayout WithCellTexts(IReadOnlyDictionary<int, string>? texts) {
            if (ReferenceEquals(CellTexts, texts)) return this;
            var copy = (LabelLayout)MemberwiseClone();
            copy.CellTexts = texts;
            return copy;
        }

        /// <summary>Adds these labels to a layout that holds the text settings of the chart.</summary>
        internal OfficeChartLayout ApplyTo(OfficeChartLayout layout, IReadOnlyList<uint> sourceIndexes) {
            ResolveSelection(sourceIndexes, out int[]? series, out var points, out var hidden);
            Dictionary<(int, int?), OfficeChartLabelSettings>? overrides = null;
            if (Overrides != null) {
                ILookup<uint, int> positions = Enumerable.Range(0, sourceIndexes.Count).ToLookup(index => sourceIndexes[index]);
                overrides = new Dictionary<(int, int?), OfficeChartLabelSettings>();
                foreach (KeyValuePair<(uint Series, int? Point), LabelLayout> entry in Overrides)
                    foreach (int index in positions[entry.Key.Series])
                        overrides[(index, entry.Key.Point)] = entry.Value.CreateSettings(layout);
            }
            return CreateSettings(layout).ApplyTo(layout) with {
                ShowDataLabels = Visible,
                ShowDataLabelPercentages = Percentages,
                ShowDataLabelLeaderLines = LeaderLines,
                DataLabelSeriesIndexes = series,
                DataLabelPointIndexes = points,
                HiddenDataLabelPointIndexes = hidden,
                DataLabelOverrides = overrides
            };
        }

        /// <summary>Adds the colours and box of these labels to a style.</summary>
        internal OfficeChartStyle ApplyTo(OfficeChartStyle style) => CreateSettings(OfficeChartLayout.Default).ApplyTo(style);

        private OfficeChartLabelSettings CreateSettings(OfficeChartLayout chart) => new() {
            Values = Values, Percentages = Percentages, Categories = Categories, SeriesNames = SeriesNames, Sizes = Sizes, LegendKeys = Keys,
            ShowCellText = ShowsCellText, CellTexts = CellTexts, LeaderLines = LeaderLines, LeaderLine = LeaderLine, Width = Width, Height = Height,
            // Office puts a percentage below the category name unless the value or a stored separator joins them.
            Separator = Separator ?? (Categories && Percentages && !Values ? "\n" : null), NumberFormat = NumberFormat, Position = Position,
            FontSize = OfficeChartValues.Points(FontSize) ?? chart.DataLabelFontSize,
            FontFamily = FontFamily ?? chart.DataLabelFontFamily,
            FontStyle = FontStyle ?? chart.DataLabelFontStyle,
            TextColor = TextColor, FillColor = Fill, BorderColor = Border,
            BorderWidth = OfficeChartValues.Points(BorderWidth), BorderDash = BorderDash,
            Text = Text, MovedRight = MovedRight, MovedDown = MovedDown
        };

        /// <summary>Maps the native series selection onto the positions of the projected series.</summary>
        private void ResolveSelection(IReadOnlyList<uint> sourceIndexes, out int[]? series,
            out Dictionary<int, IReadOnlyCollection<int>>? points, out Dictionary<int, IReadOnlyCollection<int>>? hidden) {
            series = null; points = null; hidden = null;
            if (!Visible) return;
            if (LabeledSeries != null)
                series = Enumerable.Range(0, sourceIndexes.Count).Where(index => LabeledSeries.Contains(sourceIndexes[index])).ToArray();
            points = Map(LabeledPoints, sourceIndexes);
            hidden = Map(HiddenPoints, sourceIndexes);
        }

        private static Dictionary<int, IReadOnlyCollection<int>>? Map(Dictionary<uint, HashSet<int>>? source, IReadOnlyList<uint> sourceIndexes) {
            if (source == null || source.Count == 0) return null;
            var map = new Dictionary<int, IReadOnlyCollection<int>>();
            for (int index = 0; index < sourceIndexes.Count; index++)
                if (source.TryGetValue(sourceIndexes[index], out HashSet<int>? set) && set.Count > 0) map[index] = set.ToArray();
            return map.Count == 0 ? null : map;
        }
    }

    /// <summary>
    /// Reads the data labels of every chart group into one shared label layout. Series-level labels
    /// override their group's settings element by element; per-point labels that only delete or repeat
    /// the series label are kept as point selections, and other settings of a series or point as overrides. Points whose cells
    /// <paramref name="visibility"/> hides have no say in the labels, and the labels of the others follow them to their drawn positions.
    /// </summary>
    internal static LabelLayout ReadLabels(OfficeXmlNode chart, OfficeXmlNode scheme = default, SourceVisibility? visibility = null) {
        LabelLayout? selected = null;
        var labeledSeries = new HashSet<uint>();
        var hiddenPoints = new Dictionary<uint, HashSet<int>>();
        var labeledPoints = new Dictionary<uint, HashSet<int>>();
        var overrides = new Dictionary<(uint Series, int? Point), LabelLayout>();
        bool everySeriesLabeled = true;
        void Select(LabelLayout layout) {
            QualifyLeftOutParts(layout);
            selected ??= layout;
        }
        foreach (OfficeXmlNode layer in chart.Child(NsC, "plotArea").Children()) {
            if (!layer.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
            bool radial = IsPieSeriesGroup(layer);
            bool bubble = layer.IsChart("bubbleChart");
            if (bubble && !HasEnabledBubbleDataLabels(layer) && !layer.ContentDescendants(NsC, "dLbls").Any(labels => ReadRangeTextFlag(labels) == true)) continue;
            OfficeXmlNode groupLabels = layer.Child(NsC, "dLbls");
            LabelLayout group = ReadLabelSet(chart, groupLabels, null, radial, scheme);
            List<OfficeXmlNode> groupPoints = groupLabels.Children(NsC, "dLbl").ToList();
            int position = 0;
            foreach (OfficeXmlNode series in layer.Children()) {
                if (series.LocalName != "ser") continue;
                uint key = series.Child(NsC, "idx").UIntVal() ?? (uint)position;
                position++;
                OfficeXmlNode values = series.Child(NsC, "val");
                int[]? shown = SourceVisibility.VisibleOffsets(visibility, values.IsNone ? series.Child(NsC, "yVal") : values);
                // Without any value, X or bubble size no point of the series is drawn. Bubbles with text for X are counted instead.
                bool countsPoints = bubble && !CachePoints(series.Child(NsC, "xVal"), numeric: true).Any();
                if (new[] { "val", "xVal", "yVal", "bubbleSize" }.Any(name => (name != "xVal" || !countsPoints) && SourceVisibility.VisibleOffsets(visibility, series.Child(NsC, name))?.Length == 0)) continue;
                OfficeXmlNode seriesLabels = series.Child(NsC, "dLbls");
                LabelLayout inherited = group.WithCellTexts(ReadCellTexts(series, shown, out bool missingTexts));
                LabelLayout effective = seriesLabels.IsNone ? inherited : ReadLabelSet(chart, seriesLabels, inherited, radial, scheme);
                // Labels that show nothing but cell texts are not visible without them, and are reported too.
                bool needsTexts = effective.RangeText;
                if (effective.Visible) {
                    Select(effective);
                    labeledSeries.Add(key);
                    if (effective.NeedsOverride || !effective.SameAs(selected!)) overrides[(key, null)] = effective;
                } else {
                    everySeriesLabeled = false;
                    QualifyLeftOutParts(effective);
                }
                // Group point entries apply to every series; the series' own entries for a point replace them.
                var points = new Dictionary<uint, OfficeXmlNode>();
                foreach (OfficeXmlNode point in groupPoints.Concat(seriesLabels.Children(NsC, "dLbl").ToList()))
                    if (point.Child(NsC, "idx").UIntVal() is uint pointIndex && pointIndex <= int.MaxValue &&
                        (shown == null ? (int)pointIndex : Array.BinarySearch(shown, (int)pointIndex)) is int drawn && drawn >= 0) points[(uint)drawn] = point;
                foreach (KeyValuePair<uint, OfficeXmlNode> entry in points) {
                    OfficeXmlNode point = entry.Value;
                    int pointIndex = (int)entry.Key;
                    if (point.Child(NsC, "delete") is { IsNone: false } deleted && deleted.BoolVal() != false) {
                        if (effective.Visible) Add(hiddenPoints, key, pointIndex);
                        continue;
                    }
                    LabelLayout own = ReadLabelSet(chart, point, effective, radial, scheme);
                    needsTexts |= own.RangeText;
                    bool customized = ReadCustomLabel(chart, point, scheme, own);
                    if (!own.Visible) {
                        if (effective.Visible) Add(hiddenPoints, key, pointIndex);
                        continue;
                    }
                    if (effective.Visible) QualifyLeftOutParts(own);
                    else {
                        Select(own);
                        Add(labeledPoints, key, pointIndex);
                    }
                    // The text and place of a label are never those of the whole chart.
                    if (customized || own.NeedsOverride && !effective.Visible || !own.SameAs(effective.Visible ? effective : selected!)) overrides[(key, pointIndex)] = own;
                }
                if (missingTexts && needsTexts)
                    OfficeOpenXmlChartFidelityScope.Approximate("The cell texts of the data labels are not stored in the chart.",
                        "Data labels taken from cells whose texts are not stored in the chart are drawn without them.");
            }
        }
        if (selected == null) return new LabelLayout();
        if (!everySeriesLabeled) selected.LabeledSeries = labeledSeries;
        selected.HiddenPoints = hiddenPoints.Count == 0 ? null : hiddenPoints;
        selected.LabeledPoints = labeledPoints.Count == 0 ? null : labeledPoints;
        selected.Overrides = overrides.Count == 0 ? null : overrides;
        return selected;
    }

    // The text typed into a label, the distance it was dragged and the size it was given. Returns whether it has any of them.
    private static bool ReadCustomLabel(OfficeXmlNode chart, OfficeXmlNode label, OfficeXmlNode scheme, LabelLayout current) {
        OfficeXmlNode text = label.Child(NsC, "tx"), rich = text.Child(NsC, "rich"), place = label.Child(NsC, "layout").Child(NsC, "manualLayout");
        OfficeXmlNode size = LabelExtensions(label).FirstOrDefault(element => element.LocalName == "layout");
        OfficeXmlNode ownSize = size.IsNone ? default : size.Child(NsC, "manualLayout");
        if (rich.Exists) {
            int elements = 0, characters = 0;
            for (OfficeXmlNode element = rich.FirstChild; OfficeOpenXmlChartFidelityScope.IsProjecting && element.Exists;) {
                if (element.Is(NsA, "t")) characters += element.InnerText.Length;
                if (++elements > 8192 || characters > 4096) {
                    OfficeOpenXmlChartFidelityScope.Record("An oversized custom data label is drawn as a standard label.");
                    return false;
                }
                OfficeXmlNode following = element.FirstChild;
                while (following.IsNone && element != rich) {
                    following = element.NextSibling;
                    element = element.Parent;
                }
                element = following;
            }
            IOfficeChartPart? part = ChartPartOf(chart);
            OfficeXmlNode colorMap = part == null ? default : OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(part);
            var inherited = new NativeText(current.FontSize, current.FontStyle, current.TextColor, current.FontFamily);
            IReadOnlyList<(OfficeXmlNode Run, NativeText Text)>? formats = null;
            ReadTextOrApproximate(() => {
                formats = ReadLabelRuns(label, scheme, colorMap, inherited);
                return default;
            }, "data label");
            var runs = new List<OfficeChartLabelRun>();
            Dictionary<string, string>? cellFields = null;
            // The formats are in the order of the runs, without those that have no text.
            int next = 0;
            bool follows = false;
            foreach (OfficeXmlNode paragraph in rich.Children(NsA, "p")) {
                if (follows) runs.Add(new OfficeChartLabelRun("\n"));
                follows = true;
                foreach (OfficeXmlNode run in paragraph.Children()) {
                    if (run.Is(NsA, "br")) runs.Add(new OfficeChartLabelRun("\n"));
                    if (!run.Is(NsA, "r") && !run.Is(NsA, "fld")) continue;
                    NativeText format = formats != null && next < formats.Count && formats[next].Run == run ? formats[next++].Text : inherited;
                    runs.Add(ReadLabelRun(run, cellFields ??= ReadCellFields(label)) with { FontSize = format.Size, FontFamily = format.Family, FontStyle = format.Style, Color = format.Color });
                }
            }
            current.Text = runs;
        } else if (text.Exists) ApproximateCustomLabel();
        if (place.Exists) {
            if (place.ChildVal(NsC, "xMode") == "edge" || place.ChildVal(NsC, "yMode") == "edge") ApproximateCustomLabel();
            else {
                // A label can't be moved by more than the size of the chart.
                current.MovedRight = Math.Max(-1D, Math.Min(1D, ReadShare(place, "x") ?? 0D));
                current.MovedDown = Math.Max(-1D, Math.Min(1D, ReadShare(place, "y") ?? 0D));
            }
        }
        if (ownSize.Exists) {
            current.Width = ReadShare(ownSize, "w") is double width && width > 0D ? Math.Min(1D, width) : null;
            current.Height = ReadShare(ownSize, "h") is double height && height > 0D ? Math.Min(1D, height) : null;
        }
        return text.Exists || place.Exists || ownSize.Exists;

        static double? ReadShare(OfficeXmlNode layout, string name) => layout.Child(NsC, name).DoubleVal() is double share && !double.IsNaN(share) ? share : null;
    }

    private static void ApproximateCustomLabel() =>
        OfficeOpenXmlChartFidelityScope.Approximate("Custom data label text or placement cannot be projected.",
            "A data label with text or a position that cannot be read is drawn as a standard label.");

    // A field shows the current value of its part. One for another cell shows the text stored for that cell.
    private static OfficeChartLabelRun ReadLabelRun(OfficeXmlNode run, Dictionary<string, string> cellFields) {
        string text = run.Child(NsA, "t").InnerText;
        if (!run.Is(NsA, "fld")) return new OfficeChartLabelRun(text);
        switch (run.Attribute("type")) {
            case "VALUE": case "YVALUE": return new OfficeChartLabelRun(text, OfficeChartLabelField.Value);
            case "XVALUE": return new OfficeChartLabelRun(text, OfficeChartLabelField.XValue);
            case "CATEGORYNAME": return new OfficeChartLabelRun(text, OfficeChartLabelField.Category);
            case "SERIESNAME": return new OfficeChartLabelRun(text, OfficeChartLabelField.Series);
            case "PERCENTAGE": return new OfficeChartLabelRun(text, OfficeChartLabelField.Percentage);
            case "BUBBLESIZE": return new OfficeChartLabelRun(text, OfficeChartLabelField.BubbleSize);
            case "CELLRANGE": return new OfficeChartLabelRun(text, OfficeChartLabelField.CellText);
        }
        return new OfficeChartLabelRun(run.Attribute("id") is string id && cellFields.TryGetValue(id, out string? cached) ? cached : text);
    }

    // The stored texts of the fields that show other cells, by the id of the field.
    private static Dictionary<string, string> ReadCellFields(OfficeXmlNode label) {
        var fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (OfficeXmlNode entry in LabelExtensions(label).Where(element => element.LocalName == "dlblFTEntry")) {
            OfficeXmlNode id = entry.Children().ToList().FirstOrDefault(child => child.LocalName == "txfldGUID");
            OfficeXmlNode cached = entry.DescendantsWhere(element => element.Is(NsC, "v"), includeExtensionMarkup: true).FirstOrDefault();
            if (!id.IsNone && !cached.IsNone && !fields.ContainsKey(id.InnerText.Trim())) fields.Add(id.InnerText.Trim(), cached.InnerText);
        }
        return fields;
    }

    private static IEnumerable<OfficeXmlNode> LabelExtensions(OfficeXmlNode owner) =>
        owner.Children(NsC, "extLst").ToList().SelectMany(list => list.DescendantsWhere(_ => true, includeExtensionMarkup: true));

    // The texts a series stores for labels that show cells, by drawn point; null when it stores no range, or one without its texts.
    private static IReadOnlyDictionary<int, string>? ReadCellTexts(OfficeXmlNode series, int[]? shown, out bool missing) {
        OfficeXmlNode range = LabelExtensions(series).FirstOrDefault(element => element.LocalName == "datalabelsRange");
        missing = !range.IsNone && !range.DescendantsWhere(element => element.LocalName == "dlblRangeCache", includeExtensionMarkup: true).Any();
        if (range.IsNone || missing) return null;
        var texts = new Dictionary<int, string>();
        foreach (OfficeXmlNode point in range.DescendantsWhere(element => element.Is(NsC, "pt"), includeExtensionMarkup: true)) {
            if (point.Attribute("idx") is not string index || !int.TryParse(index, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int source)) continue;
            int drawn = shown == null ? source : Array.BinarySearch(shown, source);
            if (drawn >= 0) texts[drawn] = point.Child(NsC, "v").InnerText;
        }
        return texts;
    }

    private static void Add(Dictionary<uint, HashSet<int>> map, uint series, int point) {
        if (!map.TryGetValue(series, out HashSet<int>? points)) map[series] = points = new HashSet<int>();
        points.Add(point);
    }

    // Bubble sizes are left out of labels outside bubble charts.
    private static void QualifyLeftOutParts(LabelLayout layout) {
        if (layout.BubbleSizes)
            OfficeOpenXmlChartFidelityScope.Approximate("The native data label overrides cannot be projected.",
                "Bubble sizes in data labels are left out.");
    }

    /// <summary>
    /// Reads one <c>c:dLbls</c> or <c>c:dLbl</c>; elements it omits come from <paramref name="inherited"/>. A hidden
    /// set keeps its position, format and text, so a point that shows its label inherits them.
    /// </summary>
    private static LabelLayout ReadLabelSet(OfficeXmlNode chart, OfficeXmlNode labels, LabelLayout? inherited, bool radial,
        OfficeXmlNode scheme) {
        if (labels.IsNone) return inherited ?? new LabelLayout();
        if (labels.Child(NsC, "delete") is { IsNone: false } deleted && deleted.BoolVal() != false) return new LabelLayout();
        OfficeXmlNode separator = labels.Child(NsC, "separator");
        string? separatorText = separator.IsNone ? inherited?.Separator : separator.InnerText;
        if (!separator.IsNone && string.IsNullOrEmpty(separator.InnerText)) {
            OfficeOpenXmlChartFidelityScope.Approximate("An empty native data label separator cannot be projected.",
                "An empty data label separator is drawn as the default separator.");
            separatorText = null;
        }
        if (separatorText?.Length > OfficeChartLayout.MaxDataLabelSeparatorCharacters) {
            OfficeOpenXmlChartFidelityScope.Approximate("The native data label separator exceeds the supported rendered-text limit.",
                "A data label separator longer than the rendered-text limit is drawn as the default separator.");
            separatorText = null;
        }
        bool bubble = labels.Ancestor(NsC, "bubbleChart").Exists;
        bool sizes = Flag(labels, "showBubbleSize", bubble ? inherited?.Sizes : inherited?.BubbleSizes);
        OfficeXmlNode leaders = radial ? labels.Child(NsC, "leaderLines") : LabelExtensions(labels).FirstOrDefault(element => element.LocalName == "leaderLines");
        var current = new LabelLayout {
            Values = Flag(labels, "showVal", inherited?.Values),
            Categories = Flag(labels, "showCatName", inherited?.Categories),
            SeriesNames = Flag(labels, "showSerName", inherited?.SeriesNames),
            Percentages = radial && Flag(labels, "showPercent", inherited?.Percentages),
            // Beside slices leader lines are part of the labels; elsewhere Office draws only those of the extension.
            LeaderLines = radial ? Flag(labels, "showLeaderLines", inherited?.LeaderLines) : ReadExtensionFlag(labels, "showLeaderLines") ?? inherited?.LeaderLines ?? false,
            LeaderLine = inherited?.LeaderLine,
            Keys = Flag(labels, "showLegendKey", inherited?.Keys),
            KeysAlone = !bubble,
            BubbleSizes = !bubble && sizes,
            Sizes = bubble && sizes,
            RangeText = ReadRangeTextFlag(labels) ?? inherited?.RangeText ?? false,
            CellTexts = inherited?.CellTexts,
            Separator = separatorText,
            NumberFormat = inherited?.NumberFormat,
            Position = inherited?.Position ?? OfficeChartDataLabelPosition.BestFit,
            FontSize = inherited?.FontSize, FontFamily = inherited?.FontFamily, FontStyle = inherited?.FontStyle, TextColor = inherited?.TextColor,
            Fill = inherited?.Fill, Border = inherited?.Border, BorderWidth = inherited?.BorderWidth, BorderDash = inherited?.BorderDash
        };
        if (labels.Child(NsC, "dLblPos") is { IsNone: false } position)
            current.Position = ReadLabelPosition(position.Val());
        if (leaders.Exists && leaders.Child(NsC, "spPr") is { IsNone: false } leaderShape) {
            Surface line = ReadLabelSurface(chart, leaderShape, scheme, "Leader lines of data labels are drawn with their default formatting.");
            if (line.NoOutline) current.LeaderLines = false;
            else if (line.Stroke.HasValue || line.Width.HasValue || line.Dash.HasValue)
                current.LeaderLine = new OfficeChartLeaderLine(line.Stroke, line.Width ?? 0.75D, line.Dash);
        }
        if (current.Visible || !labels.Child(NsC, "txPr").IsNone) {
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            try {
                ReadLabelText(chart, labels, scheme, current);
            } catch (NotSupportedException exception) when (OfficeOpenXmlChartFidelityScope.AllowsApproximation) {
                OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
                OfficeOpenXmlChartFidelityScope.Record("The data label text is drawn with its inherited formatting: " + exception.Message);
            }
        }
        if (labels.Child(NsC, "numFmt") is { IsNone: false })
            // Labels linked to their cells have no format of their own.
            current.NumberFormat = OfficeOpenXmlChartSourceFormats.FollowsCells(labels) ? null
                : OfficeOpenXmlChartSecondaryAxis.ReadDrawableNumberFormat(labels, "data label") ?? "General";
        // Typed text shows a label, with its box, whatever parts are turned off.
        if (!current.Visible && labels.Child(NsC, "tx").IsNone) return current;
        foreach (OfficeXmlNode child in labels.Children()) {
            if (child.NamespaceId == NsC) {
                switch (child.LocalName) {
                    case "idx": case "delete": case "layout": case "tx": case "txPr": case "showVal": case "showCatName":
                    case "showSerName": case "showPercent": case "showLegendKey": case "showBubbleSize": case "showLeaderLines":
                    case "separator": case "numFmt": case "dLblPos": case "dLbl": case "leaderLines":
                        continue;
                    case "spPr":
                        Surface box = ReadLabelSurface(chart, child, scheme, "Data label fills and borders are left out.");
                        current.Fill = box.NoFill ? null : box.Fill;
                        current.Border = box.NoOutline ? null : box.Stroke;
                        current.BorderWidth = box.Width;
                        current.BorderDash = box.Dash;
                        continue;
                    case "extLst":
                        continue;
                }
            }
            OfficeOpenXmlChartFidelityScope.Approximate("The native data label appearance cannot be projected.",
                "Data label formatting the renderer cannot draw is left out.");
        }
        return current;
    }

    private static OfficeChartDataLabelPosition ReadLabelPosition(string? value) => value switch {
        null or "bestFit" => OfficeChartDataLabelPosition.BestFit,
        "b" => OfficeChartDataLabelPosition.Bottom, "t" => OfficeChartDataLabelPosition.Top,
        "l" => OfficeChartDataLabelPosition.Left, "r" => OfficeChartDataLabelPosition.Right,
        "ctr" => OfficeChartDataLabelPosition.Center, "inBase" => OfficeChartDataLabelPosition.InsideBase,
        "inEnd" => OfficeChartDataLabelPosition.InsideEnd, "outEnd" => OfficeChartDataLabelPosition.OutsideEnd,
        _ => ApproximatePosition()
    };

    private static OfficeChartDataLabelPosition ApproximatePosition() {
        OfficeOpenXmlChartFidelityScope.Approximate("The native data label position cannot be projected.",
            "Data labels in an unknown position are drawn at the best-fit position.");
        return OfficeChartDataLabelPosition.BestFit;
    }

    // Label text comes from the label's text properties only; a custom rich-text label is drawn as a standard one.
    // A label that names some text properties keeps the rest from its group or series.
    private static void ReadLabelText(OfficeXmlNode chart, OfficeXmlNode labels, OfficeXmlNode scheme, LabelLayout current) {
        OfficeXmlNode properties = labels.Child(NsC, "txPr");
        bool inherits = current.FontSize.HasValue || current.FontFamily != null || current.FontStyle.HasValue || current.TextColor.HasValue;
        if (properties.IsNone && inherits) return;
        IOfficeChartPart? chartPart = ChartPartOf(chart);
        OfficeXmlNode colorMap = chartPart == null ? default : OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart);
        if (inherits) {
            NativeText parent = new NativeText(current.FontSize, current.FontStyle, current.TextColor, current.FontFamily);
            NativeText own = ReadTextPropertyDefaults(parent, properties, scheme, colorMap);
            current.FontSize = own.Size;
            current.FontFamily = own.Family;
            current.FontStyle = own.Style;
            current.TextColor = own.Color;
            return;
        }
        NativeText chartText = ReadTextPropertyDefaults(default, chart.Parent.Child(NsC, "txPr"), scheme, colorMap);
        NativeText text = ReadTextPropertyDefaults(chartText, properties, scheme, colorMap);
        // A hidden label set only passes its text on to points that show their labels; the chart style's
        // label text applies to labels that are drawn.
        NativeText styled = chartPart == null || !current.Visible ? default : ReadChartStyleLabelText(chartPart, scheme);
        if (current.Visible && !properties.IsNone && chartPart != null && chartPart.ChartStyles(1).Count > 0) {
            NativeText explicitText = ReadTextPropertyDefaults(default, properties, scheme, colorMap);
            NativeText inheritedText = ReadTextPropertyDefaults(styled, properties, scheme, colorMap);
            if (styled.Size.HasValue && !explicitText.Size.HasValue ||
                styled.Style.HasValue && !explicitText.Style.HasValue ||
                styled.Style.HasValue && inheritedText.Style != explicitText.Style ||
                styled.Color.HasValue && !explicitText.Color.HasValue ||
                styled.Family != null && explicitText.Family == null)
                OfficeOpenXmlChartFidelityScope.Approximate("Styled chart data-label text inheritance cannot be projected.",
                    "Data label text inherited from the chart style is drawn with the label's own text settings.");
        }
        current.FontSize = text.Size ?? styled.Size;
        current.FontFamily = text.Family ?? styled.Family;
        current.FontStyle = text.Style ?? styled.Style;
        current.TextColor = text.Color ?? styled.Color;
    }

    private static Surface ReadLabelSurface(OfficeXmlNode chart, OfficeXmlNode shape, OfficeXmlNode scheme, string notice) {
        int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
        try {
            IOfficeChartPart? part = ChartPartOf(chart);
            return ReadSurface(shape, scheme, part == null ? default : OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(part));
        } catch (NotSupportedException) when (OfficeOpenXmlChartFidelityScope.AllowsApproximation) {
            OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
            OfficeOpenXmlChartFidelityScope.Record(notice);
            return default;
        }
    }

    // The c15 showDataLabelsRange flag in the label extension list; null when the labels do not set it.
    private static bool? ReadRangeTextFlag(OfficeXmlNode labels) => ReadExtensionFlag(labels, "showDataLabelsRange");

    private static bool? ReadExtensionFlag(OfficeXmlNode labels, string localName) {
        OfficeXmlNode flag = LabelExtensions(labels).FirstOrDefault(element => element.LocalName == localName);
        if (flag.IsNone) return null;
        string? value = flag.Attributes().FirstOrDefault(attribute => attribute.LocalName == "val").Value;
        return value is null or "1" or "true";
    }

    private static bool Flag(OfficeXmlNode labels, string localName, bool? inherited) =>
        labels.Child(NsC, localName) is { IsNone: false } flag ? flag.BoolVal() != false : inherited ?? false;
}
