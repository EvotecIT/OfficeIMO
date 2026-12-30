using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Internal;

namespace OfficeIMO.Excel.LegacyXls.Projection;

/// <summary>Maps qualified worksheet-linked BIFF chart series to the native Excel chart authoring model.</summary>
internal sealed class LegacyXlsEditableChart {
    private readonly record struct Group(OfficeChartType Type, OfficeChartAxisGroup Axis, LegacyXlsChartBarOptions? Bar);
    private sealed class Series {
        internal string? Name, NameFormula, Categories, Values, Color;
        internal ushort? GroupIndex;
        internal OfficeChartType Type;
        internal LegacyXlsChartLineFormat? Line;
        internal OfficeLength? LineWidth, MarkerBorderWidth;
        internal LegacyXlsChartMarkerFormat? Marker;
        internal LegacyXlsChartAttachedLabel? Labels;
        internal ushort? Order;
        internal bool PointLabels, Smooth, CountsCategories;
        internal int? Point;
        internal readonly SortedDictionary<int, string> PointColors = new();
    }

    /// <summary>The font of a chart text and its color, which is null when it is automatic.</summary>
    internal sealed record TextLook(ushort FontIndex, string? Color);

    /// <summary>What the records of one axis say about its lines, tick marks and labels.</summary>
    internal sealed class Axis {
        internal readonly Dictionary<ushort, LegacyXlsChartLineFormat> Lines = new();
        internal readonly Dictionary<ushort, OfficeLength> ExactWidths = new();
        internal LegacyXlsChartTick? Tick;
        internal TextLook? Labels, Title;
        internal LegacyXlsChartCategorySeriesRange? Categories;
        internal LegacyXlsChartValueRange? Values;
    }

    /// <summary>The most points a chart series of an .xls workbook reads its own point colors for.</summary>
    private const int MaximumPoints = 4000;

    private readonly ExcelChartOptions _options;
    private readonly OfficeChartType _type;
    private readonly ExcelChartSeriesRange[] _ranges;
    private readonly Series[] _series;
    private readonly Dictionary<(OfficeChartAxisGroup, ushort), LegacyXlsChartValueRange> _axes;
    private readonly OfficeChartLegendPosition? _legend;
    private readonly LegacyXlsChartBarOptions? _bar;
    private readonly LegacyXlsChartSheetProperties? _properties;
    private readonly LegacyXlsDrawingAnchor _anchor;
    private readonly Dictionary<(OfficeChartAxisGroup, ushort), string> _axisTitles;
    private readonly HashSet<OfficeChartAxisGroup> _reversedCategories;
    private readonly Dictionary<(OfficeChartAxisGroup, ushort), Axis> _axisLooks;
    private TextLook? _textLook, _titleLook, _legendLook;

    private LegacyXlsEditableChart(ExcelChartOptions options, OfficeChartType type, ExcelChartSeriesRange[] ranges,
        Series[] series, Dictionary<(OfficeChartAxisGroup, ushort), LegacyXlsChartValueRange> axes,
        OfficeChartLegendPosition? legend, LegacyXlsChartBarOptions? bar, LegacyXlsChartSheetProperties? properties,
        LegacyXlsDrawingAnchor anchor, Dictionary<(OfficeChartAxisGroup, ushort), string> axisTitles,
        HashSet<OfficeChartAxisGroup> reversedCategories, Dictionary<(OfficeChartAxisGroup, ushort), Axis> axisLooks) {
        _options = options;
        _type = type;
        _ranges = ranges;
        _series = series;
        _axes = axes;
        _legend = legend;
        _bar = bar;
        _properties = properties;
        _anchor = anchor;
        _axisTitles = axisTitles;
        _reversedCategories = reversedCategories;
        _axisLooks = axisLooks;
    }

    internal static LegacyXlsEditableChart? TryCreate(LegacyXlsEmbeddedChart chart, ExcelSheet sheet, LegacyXlsDrawingAnchor anchor) {
        IReadOnlyList<LegacyXlsChartRecord> records = chart.Records;
        var bounds = records.FirstOrDefault(record => record.RecordType == 0x1002);
        var properties = records.FirstOrDefault(record => record.SheetProperties != null)?.SheetProperties;
        if (bounds?.ChartWidth is not > 0 || bounds.ChartHeight is not > 0
            || anchor.StartDx > 1023 || anchor.StartDy > 255 || properties?.HasKnownEmptyCellPlottingMode == false
            || records.Any(record => record.RecordType is 0x103a or 0x1048 or 0x104b or 0x105b or 0x1063
                // Drop, high-low, series and leader lines (CrtLine), date axes and doughnut holes have no projection.
                or 0x101c
                || record.ValueRange?.LogarithmicScale == true
                || record.AxisExtension?.DateAxis == true
                || record.PieDonutPercentage is > 0))
            return null;

        var groups = new Dictionary<ushort, Group>();
        var axes = new Dictionary<(OfficeChartAxisGroup, ushort), LegacyXlsChartValueRange>();
        var series = new List<Series>();
        var axisTitles = new Dictionary<(OfficeChartAxisGroup, ushort), string>();
        var reversedCategories = new HashSet<OfficeChartAxisGroup>();
        var axisLooks = new Dictionary<(OfficeChartAxisGroup, ushort), Axis>();
        Axis? look = null;
        ushort? axisLine = null;
        int axisDepth = -1;
        bool afterTick = false;
        ushort? defaultText = null;
        LegacyXlsChartText? text = null;
        TextLook? font = null, chartFont = null, titleFont = null, legendFont = null;
        int textDepth = -1, legendDepth = -1;
        OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary;
        ushort axis = 0;
        ushort? chartGroup = null;
        string? title = null;
        string? label = null;
        OfficeChartLegendPosition? legend = null;
        Series? active = null;
        bool wholeSeriesFormat = false;
        foreach (LegacyXlsChartRecord record in records) {
            int depth = record.ContainerDepthBefore ?? 0;
            if (depth <= 1 && record.RecordType != 0x1033) {
                active = null;
                wholeSeriesFormat = false;
            }
            if (record.RecordType == 0x1003 && depth == 1) {
                active = new Series();
                series.Add(active);
            }
            if (active != null) {
                ReadSeriesRecord(active, record, ref wholeSeriesFormat);
                continue;
            }

            if (record.AxisParent.HasValue) {
                if (record.AxisParent.Value > 1) return null;
                axisGroup = record.AxisParent.Value == 0 ? OfficeChartAxisGroup.Primary : OfficeChartAxisGroup.Secondary;
            }
            if (record.AxisType.HasValue) {
                axis = record.AxisType.Value;
                axisDepth = depth;
                axisLooks[(axisGroup, axis)] = look = new Axis();
            } else if (depth <= axisDepth && record.RecordType != 0x1033) {
                axisDepth = -1;
            }
            if (look != null) {
                look.Tick ??= record.Tick;
                look.Categories ??= record.CategorySeriesRange;
                look.Values ??= record.ValueRange;
                if (record.LineFormat is { } axisLineFormat && axisLine is ushort target) look.Lines[target] = axisLineFormat;
                // The frames of the plot area and legend number their borders 0 as well.
                foreach ((ushort context, OfficeLength width) in axisDepth < 0 ? [] : record.ExactLines) {
                    if (look.Lines.TryGetValue(context, out LegacyXlsChartLineFormat? rounded) && IsWidthOf(width, rounded)) look.ExactWidths[context] = width;
                }
                if (record.LineFormat != null || record.AxisLineFormat != null) axisLine = record.AxisLineFormat?.TargetId;
            }
            if (record.ValueRange is { } scale) axes[(axisGroup, axis)] = scale;
            if (record.CategorySeriesRange is { Reversed: true } && axis == 0) reversedCategories.Add(axisGroup);
            // Data labels set for a whole chart group, rather than per series, are not projected.
            if (record.AttachedLabel is { } groupLabels && ShowsLabels(groupLabels)) return null;
            if (record.ChartGroupOptions is { } group) chartGroup = group.DrawingOrder;
            if (record.RecordType is >= 0x1017 and <= 0x101b or 0x103e or 0x103f or 0x1040 or 0x1061 or 0x1067) {
                if (chartGroup == null || ChartType(record) is not OfficeChartType type
                    || !groups.TryAdd(chartGroup.Value, new Group(type, axisGroup, record.BarOptions)))
                    return null;
            }
            if (depth <= legendDepth && record.RecordType != 0x1033) legendDepth = -1;
            if (record.Legend is { } nativeLegend) {
                legendDepth = depth;
                legend = nativeLegend.Vertical
                    ? nativeLegend.X > 2000 ? OfficeChartLegendPosition.Right : OfficeChartLegendPosition.Left
                    : nativeLegend.Y > 2000 ? OfficeChartLegendPosition.Bottom : OfficeChartLegendPosition.Top;
            }
            if (record.RecordType == 0x1025) {
                label = null;
                font = null;
                text = record.Text;
                textDepth = depth;
            }
            if (record.DefaultTextId.HasValue) defaultText = record.DefaultTextId;
            if (record.FontIndex is ushort fontIndex) {
                if (afterTick && look?.Tick is { } ticks) {
                    look.Labels ??= new TextLook(fontIndex, ticks.AutoColor ? null : ticks.RgbHex);
                } else if (depth == textDepth + 1) {
                    font = new TextLook(fontIndex, text == null || (text.Flags & 1) != 0 ? null : text.RgbHex);
                    // Texts 2 and 3 are the look of every text of the chart that has none of its own.
                    if (defaultText is 2 or 3) chartFont ??= font;
                    else if (legendDepth >= 0 && textDepth == legendDepth + 1) legendFont = font;
                    defaultText = null;
                }
            }
            afterTick = record.Tick != null;
            if (depth == textDepth + 1 && record.SeriesText is string words) label = words;
            if (depth == textDepth + 1 && record.ObjectLink is { } link) {
                switch (link.LinkedObject) {
                    case 1 when depth == 2: title = label; titleFont = font; break;
                    // Value (2) and category (3) axis titles; a series-axis title (7) belongs to 3-D charts.
                    case 2 when label != null: SetAxisTitle(1); break;
                    case 3 when label != null: SetAxisTitle(0); break;
                    case 7: return null;
                }
            }
        }

        void SetAxisTitle(ushort type) {
            axisTitles[(axisGroup, type)] = label!;
            if (axisLooks.TryGetValue((axisGroup, type), out Axis? titled)) titled.Title = font;
        }

        if (series.Count == 0 || groups.Count == 0 || series.Any(item => item.GroupIndex == null
            || !groups.ContainsKey(item.GroupIndex.Value) || item.Categories == null && !item.CountsCategories || item.Values == null))
            return null;
        var primary = groups.OrderBy(entry => entry.Key).First().Value;
        // Excel shows the categories of the first series that has them, and counts the points when none does.
        string? sharedCategories = primary.Type == OfficeChartType.Scatter ? null : series.FirstOrDefault(item => item.Categories != null)?.Categories;
        if (sharedCategories != null)
            foreach (Series item in series.Where(item => item.Categories == null)) {
                item.Categories = sharedCategories;
                item.CountsCategories = false;
            }
        else if (primary.Type != OfficeChartType.Scatter)
            sharedCategories = series[0].Values;
        if (groups.Count > 1 && groups.Values.Any(group => group.Type is OfficeChartType.Pie or OfficeChartType.Scatter
                or OfficeChartType.BarClustered or OfficeChartType.BarStacked or OfficeChartType.BarStacked100))
            return null;
        // Point-level labels, bubble-size labels and a reordered plot order have no projection.
        if (series.Any(item => item.PointLabels || item.Labels?.ShowBubbleSizes == true)
            || !InPlotOrder(series))
            return null;

        var ranges = series.Select(item => new ExcelChartSeriesRange(item.Name ?? "",
            // The cells stand in for counted categories until the chart is written.
            item.Categories ?? sharedCategories ?? item.Values!, item.Values!)).ToArray();
        var options = new ExcelChartOptions {
            Title = title,
            Row = anchor.StartRow + 1,
            Column = anchor.StartColumn + 1,
            Width = OfficeLength.Points(bounds.ChartWidth.Value / 65536d),
            Height = OfficeLength.Points(bounds.ChartHeight.Value / 65536d)
        };
        try {
            if (primary.Type == OfficeChartType.Scatter) {
                foreach (var range in ranges) ExcelChartRangeSeries.Resolve(sheet, new[] { range });
            } else {
                ExcelChartData values = ExcelChartRangeSeries.Resolve(sheet, ranges).ReadCache();
                var editable = values.Series.Select((item, index) => {
                    var definition = series[index];
                    Group group = groups[definition.GroupIndex!.Value];
                    definition.Type = group.Type;
                    return new OfficeSeries(item.Name, item.Values) {
                        ChartType = group.Type,
                        AxisGroup = group.Axis
                    };
                }).ToArray();
                options.CachedData = new OfficeChartData(series[0].CountsCategories
                    ? values.Categories.Select((_, index) => (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)) : values.Categories, editable);
            }
        } catch (ArgumentException) {
            return null;
        }

        return new LegacyXlsEditableChart(options, primary.Type, ranges, series.ToArray(), axes, legend, primary.Bar, properties, anchor,
            axisTitles, reversedCategories, axisLooks) {
            _textLook = chartFont,
            _titleLook = titleFont,
            _legendLook = legendFont
        };
    }

    internal void Write(ExcelSheet sheet, LegacyXlsWorkbook workbook) {
        ExcelChart chart = sheet.AddChart(_type, ExcelChartDataRange.From(_ranges), _options);
        chart.ApplyLegacyChartMetadata(_series.Select(series => series.NameFormula).ToArray(), _bar, _properties, _anchor, _legend.HasValue,
            _series.Select(series => series.CountsCategories).ToArray());
        if (_legend.HasValue) chart.SetLegend(_legend, overlay: false);

        for (int index = 0; index < _series.Length; index++) {
            Series series = _series[index];
            if (_type == OfficeChartType.Scatter || series.Type is OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100) {
                if (series.Line is { Style: 5 }) chart.SetSeriesNoFill(index);
                else if (series.Line is { Automatic: false } stroke && OfficeColor.TryParse(stroke.RgbHex, out OfficeColor lineColor))
                    chart.SetSeriesLineColor(index, lineColor, series.LineWidth ?? stroke.Width);
                if (series.Marker is { MarkerType: 0 }) chart.SetSeriesMarker(index, OfficeChartMarkerShape.None);
                else if (series.Marker is { Automatic: false } marker && MarkerShape(marker.MarkerType) is { } shape)
                    chart.SetSeriesMarker(index, shape, lineWidth: series.MarkerBorderWidth);
                if (series.Smooth) chart.SetSeriesSmooth(index);
            } else if (OfficeColor.TryParse(series.Color, out OfficeColor color)) {
                chart.SetSeriesFillColor(index, color);
            }
            if (_type == OfficeChartType.Pie || series.Type is OfficeChartType.ColumnClustered or OfficeChartType.ColumnStacked or OfficeChartType.ColumnStacked100
                    or OfficeChartType.BarClustered or OfficeChartType.BarStacked or OfficeChartType.BarStacked100) {
                chart.SetLegacyPointColors(index, series.PointColors);
            }
        }
        for (int index = 0; index < _series.Length; index++) {
            if (_series[index].Labels is not { } labels || !ShowsLabels(labels)) continue;
            chart.SetSeriesDataLabels(index, ExcelChart.ExplicitLabels(showValue: labels.ShowValue,
                showCategoryName: labels.ShowLabel || labels.ShowLabelAndPercent, showSeriesName: labels.ShowSeriesName,
                showPercent: labels.ShowPercent || labels.ShowLabelAndPercent));
        }
        foreach (var entry in _axisTitles) {
            if (entry.Key.Item2 == 0) chart.SetCategoryAxisTitle(entry.Value, entry.Key.Item1);
            else chart.SetValueAxisTitle(entry.Value, entry.Key.Item1);
        }
        if (_type != OfficeChartType.Scatter) {
            foreach (OfficeChartAxisGroup group in _reversedCategories) chart.SetCategoryAxisReverseOrder(true, group);
        }
        foreach (var entry in _axes) {
            var (group, axis) = entry.Key;
            var value = entry.Value;
            double? minimum = value.AutoMinimum || !IsFinite(value.Minimum) ? null : value.Minimum;
            double? maximum = value.AutoMaximum || !IsFinite(value.Maximum) ? null : value.Maximum;
            double? majorUnit = value.AutoMajorUnit || !(value.MajorUnit > 0) || !IsFinite(value.MajorUnit) ? null : value.MajorUnit;
            double? minorUnit = value.AutoMinorUnit || !(value.MinorUnit > 0) || !IsFinite(value.MinorUnit) ? null : value.MinorUnit;
            if (minimum >= maximum) continue;
            if (_type == OfficeChartType.Scatter) {
                if (axis == 0) chart.SetScatterXAxisScale(minimum, maximum, majorUnit, minorUnit, reverseOrder: value.Reversed);
                else chart.SetScatterYAxisScale(minimum, maximum, majorUnit, minorUnit, reverseOrder: value.Reversed);
            } else if (axis == 1) {
                chart.SetValueAxisScale(minimum, maximum, majorUnit, minorUnit, reverseOrder: value.Reversed, axisGroup: group);
            }
        }
        chart.ApplyLegacyTextLooks(workbook, _textLook, _titleLook, _legendLook, _axisLooks);
        chart.ApplyLegacyAxes(_axisLooks);
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static bool ShowsLabels(LegacyXlsChartAttachedLabel labels) => (labels.Flags & 0x0077) != 0;

    /// <summary>Whether each chart group plots its series in record order, which the projection keeps.</summary>
    private static bool InPlotOrder(IEnumerable<Series> series) {
        foreach (var group in series.GroupBy(item => item.GroupIndex)) {
            int previous = -1;
            foreach (Series item in group) {
                if (item.Order is not ushort order) continue;
                if (order <= previous) return false;
                previous = order;
            }
        }
        return true;
    }

    // BIFF MarkerFormat.imk: 1 square, 2 diamond, 3 triangle, 4 X, 5 star, 6 and 7 short and long bars, 8 circle, 9 plus.
    private static OfficeChartMarkerShape? MarkerShape(ushort type) => type switch {
        1 => OfficeChartMarkerShape.Square,
        2 => OfficeChartMarkerShape.Diamond,
        3 => OfficeChartMarkerShape.Triangle,
        4 => OfficeChartMarkerShape.X,
        5 => OfficeChartMarkerShape.Star,
        6 or 7 => OfficeChartMarkerShape.Dash,
        8 => OfficeChartMarkerShape.Circle,
        9 => OfficeChartMarkerShape.Plus,
        _ => null
    };

    private static void ReadSeriesRecord(Series series, LegacyXlsChartRecord record, ref bool wholeSeriesFormat) {
        if (record.DataSource is { } link) {
            switch (link.SourceId) {
                case 0: series.NameFormula = link.FormulaText; break;
                case 1: series.Values = link.FormulaText; break;
                case 2:
                    series.Categories = link.FormulaText;
                    // Excel generates the categories itself (0), or none were entered (1).
                    series.CountsCategories = link.ReferenceType is 0 or 1 && link.FormulaByteCount == 0;
                    break;
            }
        }
        if (record.SeriesText != null && series.Name == null) series.Name = record.SeriesText;
        if (record.SeriesChartGroupReference is { } group) series.GroupIndex = group.ChartGroupIndex;
        if (record.DataFormatPointIndex.HasValue) {
            wholeSeriesFormat = record.DataFormatPointIndex.Value == 0xFFFF;
            series.Point = wholeSeriesFormat ? null : record.DataFormatPointIndex.Value;
            if (wholeSeriesFormat && record.DataFormatOrder.HasValue) series.Order = record.DataFormatOrder;
        }
        if (!wholeSeriesFormat) {
            if (record.AttachedLabel is { } pointLabels && ShowsLabels(pointLabels)) series.PointLabels = true;
            if (series.Point is int point && point < MaximumPoints && FillColor(record) is { } pointColor) series.PointColors[point] = pointColor;
            return;
        }
        if (record.AttachedLabel != null) series.Labels = record.AttachedLabel;
        if (record.LineFormat != null) series.Line = record.LineFormat;
        foreach ((ushort context, OfficeLength width) in record.ExactLines) {
            if (context == 0 && IsWidthOf(width, series.Line)) series.LineWidth = width;
            // Excel's own width needs no setting.
            else if (context == 1 && width != OfficeLength.Points(0.75D)) series.MarkerBorderWidth = width;
        }
        if (record.MarkerFormat != null) series.Marker = record.MarkerFormat;
        if (record.SeriesFormat?.SmoothLine == true) series.Smooth = true;
        series.Color = FillColor(record) ?? series.Color;
    }

    // A program that doesn't know the exact width can have changed the line since.
    private static bool IsWidthOf(OfficeLength exact, LegacyXlsChartLineFormat? line) => line?.Weight == LegacyXlsChartLineFormat.GetWeight(exact.ToPoints());

    private static string? FillColor(LegacyXlsChartRecord record) {
        if (record.AreaFormat is { Pattern: 1, Automatic: false } fill) return fill.ForegroundRgbHex;
        if (record.GelFrame?.ShapeProperties.FirstOrDefault(property => property.PropertyId == 0x0181) is { } color
            && (color.Value & 0xfd000000u) == 0) {
            uint rgb = color.Value;
            return $"#{rgb & 255:X2}{(rgb >> 8) & 255:X2}{(rgb >> 16) & 255:X2}";
        }
        return null;
    }

    private static OfficeChartType? ChartType(LegacyXlsChartRecord record) {
        if (record.BarOptions is { } bar) {
            return (bar.IsTransposed, bar.IsStacked, bar.IsPercentStacked) switch {
                (true, true, true) => OfficeChartType.BarStacked100,
                (true, true, false) => OfficeChartType.BarStacked,
                (true, _, _) => OfficeChartType.BarClustered,
                (false, true, true) => OfficeChartType.ColumnStacked100,
                (false, true, false) => OfficeChartType.ColumnStacked,
                _ => OfficeChartType.ColumnClustered
            };
        }
        if (record.LineOptions is { } line)
            return line.IsPercentStacked ? OfficeChartType.LineStacked100 : line.IsStacked ? OfficeChartType.LineStacked : OfficeChartType.Line;
        if (record.AreaOptions is { } area)
            return area.IsPercentStacked ? OfficeChartType.AreaStacked100 : area.IsStacked ? OfficeChartType.AreaStacked : OfficeChartType.Area;
        return record.RecordType switch {
            0x1019 => OfficeChartType.Pie,
            0x101b when record.ScatterOptions is { IsBubbleChart: false } => OfficeChartType.Scatter,
            _ => null
        };
    }
}
