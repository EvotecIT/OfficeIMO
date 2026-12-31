using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Internal;

namespace OfficeIMO.Excel.LegacyXls.Projection;

/// <summary>Maps the records of a BIFF chart to the native Excel chart authoring model. What the model cannot hold is left out and named.</summary>
internal sealed partial class LegacyXlsEditableChart {
    /// <summary>A line of a chart: its record, and its width where the file has the exact one.</summary>
    internal sealed class Stroke {
        private LegacyXlsChartLineFormat? _line;
        internal LegacyXlsChartExactLine? Exact;
        internal LegacyXlsChartLineFormat? Line {
            get => _line != null && Exact is { } exact ? _line.WithExactColor(exact) : _line;
            set => _line = value;
        }
        internal OfficeLength? Width => Exact is { } exact && IsWidthOf(exact.Width, _line) ? exact.Width : _line?.Width;
        internal bool LooksLike(Stroke other) => Line?.Style == other.Line?.Style && Line?.RgbHex == other.Line?.RgbHex && Line?.Automatic == other.Line?.Automatic && Width == other.Width;
    }

    /// <summary>The border and fill of an area of the chart.</summary>
    internal sealed class Look {
        internal readonly Stroke Border = new();
        internal LegacyXlsChartAreaFormat? Area;
        internal string? Fill;
        internal bool HasNoFill => Area is { Pattern: 0, Automatic: false };

        internal void Read(LegacyXlsChartRecord record) {
            Border.Line ??= record.LineFormat;
            foreach (LegacyXlsChartExactLine exact in record.ExactLines) if (exact.Context == 0) Border.Exact ??= exact;
            Area ??= record.AreaFormat;
            Fill = FillColor(record) ?? Fill;
        }
    }

    /// <summary>A chart group: one kind of series on one pair of axes.</summary>
    internal sealed class Group {
        internal int Depth;
        internal ushort Order;
        internal bool Varies;
        internal OfficeChartType? Type;
        internal OfficeChartAxisGroup Axis;
        internal LegacyXlsChartRecord? Kind;
        internal LegacyXlsChart3DOptions? ThreeD;
        internal IReadOnlyDictionary<ushort, int>? View;
        internal LegacyXlsChartBopPopCustomSplit? Split;
        internal readonly Series Defaults = new();
        internal readonly Dictionary<ushort, Stroke> Lines = new();
        internal readonly List<Look> Bars = new();
        internal short BarGap;
    }

    internal sealed class Series {
        internal string? Name, NameFormula, Categories, Values, Sizes, Color;
        internal bool HasNoFill;
        internal int Index;
        internal ushort? GroupIndex, Order, Parent;
        internal Group? Group;
        internal readonly Stroke Line = new();
        internal OfficeLength? MarkerBorderWidth;
        internal LegacyXlsChartMarkerFormat? Marker;
        internal LegacyXlsChartAttachedLabel? Labels;
        internal byte LabelPosition;
        internal bool LabelKey;
        internal LegacyXlsChartTrendline? Trendline;
        internal LegacyXlsChartErrorBarOptions? ErrorBars;
        internal LegacyXlsChart3DBarShapeOptions? Shape;
        internal string BarShape => (Shape?.Riser, Shape?.Taper) switch { (0, 1) => "pyramid", (0, 2) => "pyramidToMax", (1, 0) => "cylinder", (1, 1) => "cone", (1, 2) => "coneToMax", _ => "box" };
        internal bool Smooth, SolidBubbles, CountsCategories, HasMorePoints;
        internal int? Point;
        internal short Explosion;
        internal readonly SortedDictionary<int, Look> PointLooks = new();
        internal readonly SortedDictionary<int, short> PointExplosions = new();
        internal readonly SortedDictionary<int, PointLabel> PointLabels = new();
        internal readonly SortedSet<ushort> HiddenEntries = new();
        internal bool HasLegendEntryLook;
    }

    /// <summary>The label of one point where it differs from the ones of its series.</summary>
    internal sealed class PointLabel {
        internal LegacyXlsChartAttachedLabel? Shows;
        internal byte Position;
        internal string? Text;
        internal bool Deleted, Key;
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
        internal LegacyXlsChartAxisExtension? Dates;
        internal double? LogarithmBase;
        internal ushort? NumberFormat;
        /// <summary>The fill of the walls with a category axis, or of the floor with a value axis.</summary>
        internal readonly Look Wall = new();
    }

    /// <summary>The most points a chart series of an .xls workbook reads its own point looks for.</summary>
    private const int MaximumPoints = 4000;

    /// <summary>The most series a chart of an .xls workbook has, trendlines and error bars included.</summary>
    private const int MaximumSeries = 255;

    private readonly IReadOnlyList<LegacyXlsChartRecord> _records;
    private readonly List<string> _losses = new();
    private readonly List<Series> _all = new();
    private readonly List<Group> _groups = new();
    private readonly Dictionary<(OfficeChartAxisGroup, ushort), string> _axisTitles = new();
    private readonly Dictionary<(OfficeChartAxisGroup, ushort), Axis> _axes = new();
    private readonly Look _chartArea = new(), _plotArea = new(), _legendLook = new();
    private readonly LegacyXlsDrawingAnchor? _anchor;
    private ExcelChartOptions _options = new();
    private OfficeChartType _type;
    private ExcelChartSeriesRange[] _ranges = Array.Empty<ExcelChartSeriesRange>();
    private Series[] _series = Array.Empty<Series>();
    private OfficeChartLegendPosition? _legend;
    private LegacyXlsChartSheetProperties? _properties;
    private LegacyXlsChartDataTableOptions? _dataTable;
    private readonly Look _tableLook = new();
    private TextLook? _textLook, _titleLook, _legendText;
    private string? _title;
    private bool _hasAutomaticTitle;

    private LegacyXlsEditableChart(IReadOnlyList<LegacyXlsChartRecord> records, LegacyXlsDrawingAnchor? anchor) {
        _records = records;
        _anchor = anchor;
    }

    /// <summary>Gets what the chart loses, each named for a warning.</summary>
    internal IReadOnlyList<string> Losses => _losses;

    /// <summary>Reads a chart, or null when no series of it can be shown.</summary>
    internal static LegacyXlsEditableChart? TryCreate(IReadOnlyList<LegacyXlsChartRecord> records, ExcelSheet sheet, LegacyXlsDrawingAnchor? anchor) {
        var chart = new LegacyXlsEditableChart(records, anchor);
        chart.ReadRecords();
        if (!chart.ChooseSeries()) return null;
        chart.ReadSources(sheet);
        return chart;
    }

    private void Lose(string what) {
        if (!_losses.Contains(what)) _losses.Add(what);
    }

    private void ReadRecords() {
        _properties = _records.FirstOrDefault(record => record.SheetProperties != null)?.SheetProperties;
        Group? group = null;
        Axis? look = null;
        ushort? axisLine = null, defaultText = null;
        int axisDepth = -1, textDepth = -1, legendDepth = -1, tableDepth = -1, activeDepth = -1;
        bool afterTick = false, afterPlotArea = false, wholeSeriesFormat = false;
        LegacyXlsChartText? text = null;
        TextLook? font = null;
        OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary;
        ushort axis = 0;
        string? label = null;
        (Series Series, ushort Point)? labeled = null;
        Series? active = null;
        Stroke? groupLine = null;
        Look? bar = null, frame = null;
        int barDepth = -1, frameDepth = -1;
        foreach (LegacyXlsChartRecord record in _records) {
            int depth = record.ContainerDepthBefore ?? 0;
            if (record.RecordType == 0x1033) continue; // Begin belongs to the record before it.
            if (tableDepth >= 0) {
                // The data table has a legend and texts of its own. Of these only the frame has lines.
                if (depth > tableDepth) {
                    _tableLook.Read(record);
                    continue;
                }
                tableDepth = -1;
            }
            // The exact lines of a chart group follow everything else in it, numbered in an order of their own.
            if (group != null && (depth == group.Depth + 1 || record.RecordType == 0x1034 && depth == group.Depth + 2)) {
                foreach (LegacyXlsChartExactLine exact in record.ExactLines)
                    if (exact.Context < 4 && group.Lines.TryGetValue((ushort)(exact.Context switch { 2 => 3, 3 => 2, _ => exact.Context }), out Stroke? line)) line.Exact = exact;
            }
            if (depth <= activeDepth) {
                active = null;
                activeDepth = -1;
                wholeSeriesFormat = false;
            }
            if (record.RecordType == 0x1003 && depth == 1) {
                active = new Series { Index = _all.Count };
                activeDepth = depth;
                _all.Add(active);
            } else if (active == null && record.DataFormatPointIndex.HasValue) {
                // A chart group holds the look its series start from, and an older chart lists the looks of its series after them.
                if (group != null && depth == group.Depth + 1) active = group.Defaults;
                else if (depth == 1 && record.DataFormatSeriesIndex is ushort described && described < _all.Count) active = _all[described];
                if (active != null) activeDepth = depth;
            }
            if (active != null) {
                ReadSeriesRecord(active, record, ref wholeSeriesFormat);
                if (active == group?.Defaults) wholeSeriesFormat = true;
                continue;
            }

            if (record.AxisParent is ushort parent) axisGroup = parent == 0 ? OfficeChartAxisGroup.Primary : OfficeChartAxisGroup.Secondary;
            if (depth <= axisDepth) axisDepth = -1;
            if (record.AxisType.HasValue) {
                axis = record.AxisType.Value;
                axisDepth = depth;
                _axes[(axisGroup, axis)] = look = new Axis();
                axisLine = null;
            }
            if (look != null && axisDepth >= 0) ReadAxisRecord(look, record, ref axisLine);

            if (group != null && depth <= group.Depth) group = null;
            if (record.ChartGroupOptions is { } options) {
                group = new Group { Depth = depth, Order = options.DrawingOrder, Varies = options.VariedDataPointColors, Axis = axisGroup };
                _groups.Add(group);
            } else if (group != null) {
                if (record.RecordType is >= 0x1017 and <= 0x101b or 0x103e or 0x103f or 0x1040 or 0x1061) {
                    group.Type = ChartType(record);
                    group.Kind = record;
                }
                group.ThreeD ??= record.ThreeDimensionalOptions;
                group.View ??= record.XmlTokenChain?.View;
                group.Split ??= record.BopPopCustomSplit;
                if (depth <= barDepth) bar = null;
                if (record.UpDownBarGap is short gap && group.Bars.Count < 2) {
                    if (group.Bars.Count == 0) group.BarGap = gap;
                    group.Bars.Add(bar = new Look());
                    barDepth = depth;
                } else {
                    bar?.Read(record);
                }
                if (record.GroupLine is ushort line) {
                    group.Lines[line] = groupLine = new Stroke();
                } else if (groupLine != null) {
                    groupLine.Line = record.LineFormat;
                    groupLine = null;
                }
            }

            if (depth <= frameDepth) frame = null;
            if (record.RecordType == 0x1032) {
                frame = depth == 1 ? _chartArea : afterPlotArea ? _plotArea : legendDepth >= 0 && depth == legendDepth + 1 ? _legendLook : null;
                frameDepth = depth;
            } else {
                frame?.Read(record);
            }
            afterPlotArea = record.RecordType == 0x1035;

            if (record.RecordType == 0x1048) Lose("its link to a pivot table");
            if (record.DataTableOptions is { } table) {
                _dataTable = table;
                tableDepth = depth;
            }
            if (depth <= legendDepth) legendDepth = -1;
            if (record.Legend is { } nativeLegend) {
                legendDepth = depth;
                _legend = nativeLegend.Vertical
                    ? nativeLegend.X > 2000 ? OfficeChartLegendPosition.Right : OfficeChartLegendPosition.Left
                    : nativeLegend.Y > 2000 ? OfficeChartLegendPosition.Bottom : OfficeChartLegendPosition.Top;
            }
            if (record.RecordType == 0x1025) {
                label = null;
                labeled = null;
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
                    if (defaultText is 2 or 3) _textLook ??= font;
                    else if (legendDepth >= 0 && textDepth == legendDepth + 1) _legendText = font;
                    defaultText = null;
                }
            }
            afterTick = record.Tick != null;
            if (depth == textDepth + 1 && record.SeriesText is string words) label = words;
            if (labeled is { } target && depth == textDepth + 1 && record.AttachedLabel is { } contents) {
                if (target.Point == 0xFFFF) target.Series.Labels = contents;
                else if (target.Point < MaximumPoints) LabelOf(target.Series, target.Point).Shows = contents;
            }
            if (depth == textDepth + 1 && record.ObjectLink is { } link) {
                switch (link.LinkedObject) {
                    case 1 when depth == 2:
                        _title = label;
                        _titleLook = font;
                        // An automatic title has no text of its own, unless the user deleted it.
                        _hasAutomaticTitle = label == null && text != null && (text.Flags & 0x0050) == 0x0010;
                        break;
                    case 2 when label != null: SetAxisTitle(1); break;
                    case 3 when label != null: SetAxisTitle(0); break;
                    case 4 when text != null && link.SeriesIndex < _all.Count:
                        labeled = (_all[link.SeriesIndex], link.DataPointIndex);
                        ReadLabel(labeled.Value.Series, labeled.Value.Point, text, label);
                        break;
                    case 7 when label != null: SetAxisTitle(2); break;
                }
            }
        }

        void SetAxisTitle(ushort type) {
            _axisTitles[(axisGroup, type)] = label!;
            if (_axes.TryGetValue((axisGroup, type), out Axis? titled)) titled.Title = font;
        }
    }

    private static void ReadAxisRecord(Axis look, LegacyXlsChartRecord record, ref ushort? axisLine) {
        look.Tick ??= record.Tick;
        look.Categories ??= record.CategorySeriesRange;
        look.Values ??= record.ValueRange;
        look.Dates ??= record.AxisExtension;
        look.LogarithmBase ??= record.LogarithmBase;
        if (record.RecordType == 0x104e) look.NumberFormat = record.NumberFormatId;
        if (record.AutomaticDateUnits is { } automatic) {
            look.Dates = look.Dates?.WithAutomatic(automatic.Units);
            if (automatic.FollowsCells) look.NumberFormat = null;
        }
        if (record.LineFormat is { } axisLineFormat && axisLine is ushort target) look.Lines[target] = axisLineFormat;
        foreach (LegacyXlsChartExactLine exact in record.ExactLines) {
            if (!look.Lines.TryGetValue(exact.Context, out LegacyXlsChartLineFormat? rounded)) continue;
            if (IsWidthOf(exact.Width, rounded)) look.ExactWidths[exact.Context] = exact.Width;
            look.Lines[exact.Context] = rounded.WithExactColor(exact);
        }
        if (record.LineFormat == null) look.Wall.Read(record);
        if (record.LineFormat != null || record.AxisLineFormat != null) axisLine = record.AxisLineFormat?.TargetId;
    }

    // A text linked to a series or one of its points is its data label.
    private static void ReadLabel(Series series, ushort point, LegacyXlsChartText text, string? words) {
        LegacyXlsChartAttachedLabel? shows = null;
        int flags = (text.Flags & 0x0004) >> 2 | (text.Flags & 0x1000) >> 11 | (text.Flags & 0x0800) >> 9 | (text.Flags & 0x4000) >> 10 | (text.Flags & 0x2000) >> 8;
        if (flags != 0) shows = new LegacyXlsChartAttachedLabel((ushort)flags);
        if (point == 0xFFFF) {
            series.Labels ??= shows;
            series.LabelPosition = text.DataLabelPosition;
            series.LabelKey = (text.Flags & 0x0002) != 0;
            return;
        }
        if (point >= MaximumPoints) {
            series.HasMorePoints = true;
            return;
        }
        PointLabel own = LabelOf(series, point);
        own.Shows ??= shows;
        own.Position = text.DataLabelPosition;
        own.Key = (text.Flags & 0x0002) != 0;
        own.Deleted = (text.Flags & 0x0040) != 0;
        if ((text.Flags & 0x0010) == 0) own.Text = words;
    }

    private static PointLabel LabelOf(Series series, int point) {
        if (!series.PointLabels.TryGetValue(point, out PointLabel? own)) series.PointLabels[point] = own = new PointLabel();
        return own;
    }

    /// <summary>Keeps the series and groups one native chart can show.</summary>
    private bool ChooseSeries() {
        if (_all.Count > MaximumSeries) {
            _all.RemoveRange(MaximumSeries, _all.Count - MaximumSeries);
            Lose($"the series after number {MaximumSeries}");
        }
        foreach (Series item in _all) {
            if (item.Parent != null || item.GroupIndex is not ushort index || index >= _groups.Count) continue;
            Group owner = _groups[index];
            item.Group = owner;
            Series defaults = owner.Defaults;
            item.Line.Line ??= defaults.Line.Line;
            item.Line.Exact ??= defaults.Line.Exact;
            item.Marker ??= defaults.Marker;
            item.Labels ??= defaults.Labels;
            item.Shape ??= defaults.Shape;
            item.Color ??= defaults.Color;
            item.Smooth |= defaults.Smooth;
            item.SolidBubbles |= defaults.SolidBubbles;
            if (item.Explosion == 0) item.Explosion = defaults.Explosion;
        }

        List<Series> kept = _all.Where(item => item.Parent == null && item.Group?.Type != null && HasValues(item)).ToList();
        if (_all.Any(item => item.Parent == null && item.Group?.Type == null)) Lose("a series that no part of the chart draws");
        if (kept.Count == 0) return false;
        if (kept.Any(item => item.HasLegendEntryLook)) Lose("the own text of its legend entries");
        if (kept.Any(item => item.HasMorePoints)) Lose($"the own labels and looks of points after number {MaximumPoints}");

        Group first = kept.Select(item => item.Group!).OrderBy(group => group.Order).First();
        var groups = kept.Select(item => item.Group!).Distinct().ToList();
        if (groups.Count > 1) {
            groups = groups.Where(group => group == first || IsCombined(first.Type!.Value) && IsCombined(group.Type!.Value)
                || IsHorizontal(first.Type!.Value) && IsHorizontal(group.Type!.Value)).ToList();
            foreach (Series left in kept.Where(item => !groups.Contains(item.Group!)))
                Lose($"the {KindName(left.Group!.Type!.Value)} series '{left.Name ?? "Series " + (left.Index + 1)}', which cannot share a chart with the {KindName(first.Type!.Value)} series");
            kept.RemoveAll(item => !groups.Contains(item.Group!));
        }

        bool flat = groups.Count > 1 || first.Axis == OfficeChartAxisGroup.Secondary || first.Type == OfficeChartType.Pie && kept.Count > 1;
        foreach (Group group in groups) {
            if (group.ThreeD == null) continue;
            if (IsSurface(group.Type!.Value)) {
                // A surface seen from above is a map of its bands.
                if (group.ThreeD.ElevationDegrees == 90) group.Type = group.Type == OfficeChartType.Surface ? OfficeChartType.SurfaceContour : OfficeChartType.SurfaceContourWireframe;
            } else if (!flat && ThreeDimensional(group.Type!.Value) is { } solid) group.Type = solid;
            else {
                Lose("its depth: the chart is flat");
                group.ThreeD = null;
            }
        }
        // High-low lines alone make a line chart a stock chart.
        if (groups.Count == 1 && first.Type == OfficeChartType.Line && first.Lines.ContainsKey(1) && !first.Lines.ContainsKey(0)
            && first.Axis == OfficeChartAxisGroup.Primary && (kept.Count == 3 && first.Bars.Count == 0 || kept.Count == 4 && first.Bars.Count > 0))
            first.Type = OfficeChartType.Stock;
        _type = first.Type!.Value;
        _series = kept.ToArray();
        return true;
    }

    private static bool IsSurface(OfficeChartType type) => type is OfficeChartType.Surface or OfficeChartType.SurfaceWireframe
        or OfficeChartType.SurfaceContour or OfficeChartType.SurfaceContourWireframe;

    private bool IsXY => _type is OfficeChartType.Scatter or OfficeChartType.Bubble;

    private static bool IsCombined(OfficeChartType type) => type is >= OfficeChartType.ColumnClustered and <= OfficeChartType.ColumnStacked100
        or OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100
        or OfficeChartType.Area or OfficeChartType.AreaStacked or OfficeChartType.AreaStacked100;

    private static bool IsHorizontal(OfficeChartType type) => type is OfficeChartType.BarClustered or OfficeChartType.BarStacked or OfficeChartType.BarStacked100;

    private static string KindName(OfficeChartType type) => IsHorizontal(type) ? "bar" : type switch {
        OfficeChartType.Pie => "pie",
        OfficeChartType.PieOfPie or OfficeChartType.BarOfPie => "split pie",
        OfficeChartType.Doughnut => "doughnut",
        OfficeChartType.Surface or OfficeChartType.SurfaceWireframe => "surface",
        OfficeChartType.Scatter => "scatter",
        OfficeChartType.Bubble => "bubble",
        OfficeChartType.Radar => "radar",
        OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100 => "line",
        OfficeChartType.Area or OfficeChartType.AreaStacked or OfficeChartType.AreaStacked100 => "area",
        _ => "column"
    };

    private static OfficeChartType? ThreeDimensional(OfficeChartType type) => type switch {
        OfficeChartType.ColumnClustered => OfficeChartType.Column3DClustered,
        OfficeChartType.ColumnStacked => OfficeChartType.Column3DStacked,
        OfficeChartType.ColumnStacked100 => OfficeChartType.Column3DStacked100,
        OfficeChartType.BarClustered => OfficeChartType.Bar3DClustered,
        OfficeChartType.BarStacked => OfficeChartType.Bar3DStacked,
        OfficeChartType.BarStacked100 => OfficeChartType.Bar3DStacked100,
        OfficeChartType.Line => OfficeChartType.Line3D,
        OfficeChartType.Area => OfficeChartType.Area3D,
        OfficeChartType.AreaStacked => OfficeChartType.Area3DStacked,
        OfficeChartType.AreaStacked100 => OfficeChartType.Area3DStacked100,
        OfficeChartType.Pie => OfficeChartType.Pie3D,
        _ => null
    };

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static bool ShowsLabels(LegacyXlsChartAttachedLabel labels) => (labels.Flags & 0x0077) != 0;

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
                case 3: series.Sizes = link.FormulaText; break;
            }
        }
        if (record.SeriesText != null && series.Name == null) series.Name = record.SeriesText;
        if (record.SeriesChartGroupReference is { } group) series.GroupIndex = group.ChartGroupIndex;
        series.Parent ??= record.ParentSeries;
        series.Trendline ??= record.Trendline;
        series.ErrorBars ??= record.ErrorBarOptions;
        if (record.LegendEntry is ushort entry) {
            if (record.HidesLegendEntry) series.HiddenEntries.Add(entry);
            else series.HasLegendEntryLook = true;
        }
        if (record.DataFormatPointIndex.HasValue) {
            wholeSeriesFormat = record.DataFormatPointIndex.Value == 0xFFFF;
            series.Point = wholeSeriesFormat ? null : record.DataFormatPointIndex.Value;
            if (wholeSeriesFormat && record.DataFormatOrder.HasValue) series.Order = record.DataFormatOrder;
        }
        if (!wholeSeriesFormat) {
            if (series.Point is not int point) return;
            if (point >= MaximumPoints) {
                series.HasMorePoints = true;
                return;
            }
            if (record.AttachedLabel is { } pointLabels) LabelOf(series, point).Shows = pointLabels;
            if (!series.PointLooks.TryGetValue(point, out Look? look)) series.PointLooks[point] = look = new Look();
            look.Read(record);
            if (record.PieFormat is { } slice) series.PointExplosions[point] = slice.ExplosionPercentage;
            return;
        }
        if (record.AttachedLabel != null) series.Labels = record.AttachedLabel;
        if (record.LineFormat != null) series.Line.Line = record.LineFormat;
        foreach (LegacyXlsChartExactLine exact in record.ExactLines) {
            if (exact.Context == 0) series.Line.Exact = exact;
            // Excel's own width needs no setting.
            else if (exact.Context == 1 && exact.Width != OfficeLength.Points(0.75D)) series.MarkerBorderWidth = exact.Width;
        }
        if (record.MarkerFormat != null) series.Marker = record.MarkerFormat;
        if (record.PieFormat != null) series.Explosion = record.PieFormat.ExplosionPercentage;
        if (record.ThreeDimensionalBarShapeOptions != null) series.Shape = record.ThreeDimensionalBarShapeOptions;
        if (record.SeriesFormat?.SmoothLine == true) series.Smooth = true;
        if (record.SeriesFormat?.ThreeDimensionalBubbles == true) series.SolidBubbles = true;
        series.Color = FillColor(record) ?? series.Color;
        if (record.AreaFormat is { } area) series.HasNoFill = area is { Pattern: 0, Automatic: false };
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
            0x1019 => record.PieDonutPercentage is > 0 ? OfficeChartType.Doughnut : OfficeChartType.Pie,
            0x101b => record.ScatterOptions is { IsBubbleChart: true } ? OfficeChartType.Bubble : OfficeChartType.Scatter,
            0x103e or 0x1040 => OfficeChartType.Radar,
            0x103f => record.FillsSurface == false ? OfficeChartType.SurfaceWireframe : OfficeChartType.Surface,
            0x1061 => record.BopPopOptions is { Subtype: 2 } ? OfficeChartType.BarOfPie : OfficeChartType.PieOfPie,
            _ => null
        };
    }
}
