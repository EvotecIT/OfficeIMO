using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>
    /// Writes one worksheet chart as a BIFF8 chart substream: column, bar, line, area, pie, doughnut, scatter, bubble, radar, stock and surface charts, flat or 3-D, with their
    /// titles, axes, legend, labels, trendlines, error bars, data table, colors and the values they were last drawn from.
    /// </summary>
    internal sealed partial class LegacyXlsChartWriter {
        private const int MaximumSeries = 255, MaximumPoints = 32000, MaximumFormattedPoints = 4000, MaximumTextLength = 255;
        private static readonly byte[] ChartBof = { 0x00, 0x06, 0x20, 0x00, 0xdb, 0x0b, 0xcc, 0x07, 0x41, 0x00, 0x00, 0x00, 0x06, 0x00, 0x00, 0x00 };

        private readonly Resources _resources;
        private readonly ExcelDocument _document;
        private readonly ExcelChart _source;
        private readonly OfficeXmlNode _chartSpace, _chart, _plot, _scheme;
        private readonly double _width, _height;
        private readonly MemoryStream _stream = new();
        private readonly List<string> _lost = new();
        private readonly List<Group> _groups = new();
        private readonly List<Series> _series = new();

        private LegacyXlsChartWriter(ExcelChart chart, Resources resources, double width, double height) {
            _resources = resources;
            _document = chart.Document;
            _source = chart;
            _chartPart = chart.ChartPart.AsChartPart();
            _chartSpace = chart.ChartPart.Root;
            _chart = _chartSpace.Child(C, "chart");
            _plot = _chart.Child(C, "plotArea");
            _scheme = resources.ColorScheme;
            _automaticColors = new OfficeOpenXmlChartAutomaticColors.SeriesResolutionContext(_chartPart);
            _width = width;
            _height = height;
        }

        /// <summary>The workbook tables a chart refers to.</summary>
        internal sealed record Resources(LegacyXlsFontTable Fonts, LegacyXlsStyleTable Styles, LegacyXlsFormulaNameIndex Names, int SheetCount, OfficeXmlNode ColorScheme);

        private sealed record Group(OfficeXmlNode Node, bool IsSecondary, OfficeXmlNode CategoryAxis, OfficeXmlNode ValueAxis, OfficeXmlNode SeriesAxis = default) {
            /// <summary>The kind of chart, which is the same for flat and 3-D ones.</summary>
            internal string Kind { get; } = Node.LocalName.Replace("3DChart", "Chart");

            internal bool IsSolid { get; } = OfficeOpenXmlChartThreeD.IsThreeD(Node);

            internal bool IsRound => Kind is "pieChart" or "doughnutChart" or "ofPieChart";

            internal bool IsXY => Kind is "scatterChart" or "bubbleChart";

            internal bool IsFilledRadar => Kind == "radarChart" && Node.ChildVal(C, "radarStyle") == "filled";

            /// <summary>Whether its series are lines with markers.</summary>
            internal bool DrawsLines => Kind == "lineChart" && !IsSolid || Kind is "stockChart" or "scatterChart" || Kind == "radarChart" && !IsFilledRadar;
        }

        private sealed record Reference(byte[] Tokens, int Count, OfficeXmlNode Cache, bool IsText);

        private sealed record Series(OfficeXmlNode Node, int Group, Reference Values, Reference? Categories, Reference? Sizes, Reference? Name, string? NameText);

        /// <summary>Builds the records of a chart, or returns null and what it uses that can't be written.</summary>
        /// <param name="chart">The chart.</param>
        /// <param name="sheetIndex">The worksheet the chart is on.</param>
        /// <param name="resources">The workbook tables the chart refers to.</param>
        /// <param name="width">The chart width in points.</param>
        /// <param name="height">The chart height in points.</param>
        /// <param name="lost">What the written chart leaves out or simplifies.</param>
        /// <param name="unsupported">What prevents writing the chart.</param>
        internal static byte[]? TryWrite(ExcelChart chart, int sheetIndex, Resources resources, double width, double height,
            out IReadOnlyList<string> lost, out string? unsupported) {
            var writer = new LegacyXlsChartWriter(chart, resources, width, height);
            lost = writer._lost;
            unsupported = writer.ReadGroups() ?? writer.ReadSeries(sheetIndex);
            if (unsupported != null) return null;
            writer.ReadExtras(sheetIndex);
            writer.WriteChart();
            if (chart.IsPivotChart) writer.Lose("link to its PivotTable");
            if (chart.ChartPart.FirstPartOfKind(ExcelPartKind.ChartDrawing).Exists) writer.Lose("shapes drawn on it");
            return writer._stream.ToArray();
        }

        // A flag that names no value is on.
        private static bool IsOn(OfficeXmlNode flag) => flag.Exists && flag.BoolVal() != false;

        private void Lose(string content) {
            if (!_lost.Contains(content)) _lost.Add(content);
        }

        private string? ReadGroups() {
            if (_plot.IsNone) return "no plot area";
            string? primaryAxis = null;
            foreach (OfficeXmlNode node in _plot.Children()) {
                if (node.NamespaceId != C || !node.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
                if (node.LocalName is not ("barChart" or "lineChart" or "areaChart" or "pieChart" or "scatterChart" or "doughnutChart" or "bubbleChart" or "radarChart" or "stockChart" or "ofPieChart")
                    && !OfficeOpenXmlChartThreeD.IsThreeD(node)) return "an unknown kind of chart";
                OfficeXmlNode[] allAxes = node.Children(C, "axId").ToList().Select(id => FindAxis(id.Val())).ToArray();
                OfficeXmlNode[] axes = allAxes.Where(axis => axis.LocalName != "serAx").ToArray();
                bool isPie = node.LocalName is "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart";
                if (!isPie && (axes.Length < 2 || axes[0].IsNone || axes[1].IsNone)) return "missing axes";
                // The axes can be listed in either order.
                if (!isPie && node.LocalName is not ("scatterChart" or "bubbleChart") && axes[0].LocalName == "valAx" && axes[1].LocalName != "valAx") Array.Reverse(axes, 0, 2);
                bool isSecondary = false;
                if (!isPie) {
                    primaryAxis ??= axes[1].ChildVal(C, "axId");
                    isSecondary = axes[1].ChildVal(C, "axId") != primaryAxis;
                }
                _groups.Add(new Group(node, isSecondary, isPie ? default : axes[0], isPie ? default : axes[1],
                    isPie ? default : allAxes.FirstOrDefault(axis => axis.LocalName == "serAx")));
            }
            if (_groups.Count == 0) return "no chart type";
            // A series names its group by its place in the file, where the groups of the secondary axes come last.
            Group[] placed = _groups.OrderBy(group => group.IsSecondary).ToArray();
            _groups.Clear();
            _groups.AddRange(placed);
            if (_groups.Count > 1 && _groups.Any(group => group.IsSolid || group.IsRound || group.IsXY || group.Kind == "radarChart" || IsHorizontal(group))) return "a combination other than columns, lines and areas";
            if (_groups[0].Kind == "ofPieChart" && _groups[0].Node.Children(C, "ser").ToList().Count > 1) return "a pie-of-pie or bar-of-pie chart with more than one series";
            if (_groups.GroupBy(group => (group.Kind == "stockChart" ? "lineChart" : group.Kind, group.IsSecondary)).Any(same => same.Count() > 1)) return "two groups of the same chart type on one axis";
            return null;
        }

        private static bool IsHorizontal(Group group) => group.Kind == "barChart" && group.Node.ChildVal(C, "barDir") == "bar";

        private OfficeXmlNode FindAxis(string? id) => id == null ? default : _plot.Children().ToList()
            .FirstOrDefault(node => node.NamespaceId == C && node.LocalName is "catAx" or "valAx" or "dateAx" or "serAx" && node.ChildVal(C, "axId") == id);

        private string? ReadSeries(int sheetIndex) {
            int remainingPoints = 100_000;
            foreach ((OfficeXmlNode node, int group) in _groups.SelectMany((group, index) => group.Node.Children(C, "ser").ToList().Select(series => (series, index)))
                         .OrderBy(item => item.series.Child(C, "order").UInt32Val() ?? uint.MaxValue)) {
                bool isScatter = _groups[group].IsXY;
                OfficeXmlNode values = node.Child(C, isScatter ? "yVal" : "val"), categories = node.Child(C, isScatter ? "xVal" : "cat"), name = node.Child(C, "tx");
                if (!TryReadReference(values, sheetIndex, out Reference? valueReference) || valueReference == null) return "values that aren't a single range of cells of the workbook";
                if (!TryReadReference(categories, sheetIndex, out Reference? categoryReference)) return "categories that aren't a single range of cells of the workbook";
                if (!TryReadReference(node.Child(C, "bubbleSize"), sheetIndex, out Reference? sizeReference)) return "bubble sizes that aren't a single range of cells of the workbook";
                remainingPoints -= Math.Max(Math.Max(valueReference.Count, categoryReference?.Count ?? 0), sizeReference?.Count ?? 0);
                if (remainingPoints < 0) return "more than 100,000 points across chart series";
                if (valueReference.Count > MaximumPoints || categoryReference?.Count > MaximumPoints || sizeReference?.Count > MaximumPoints) return $"more than {MaximumPoints:N0} points in a series";
                // A name from cells that can't be referred to keeps its text.
                string? nameText = name.Child(C, "v").Exists ? name.ChildText(C, "v") : ReadCachedText(name.Child(C, "strRef").Child(C, "strCache"));
                if (!TryReadReference(name, sheetIndex, out Reference? nameReference)) Lose("reference of a series name");
                if (categoryReference is { IsText: true } && _groups[group].CategoryAxis is { Exists: true, LocalName: "dateAx" }
                    && categoryReference.Cache.Children(C, "pt").ToList().All(point => double.TryParse(point.ChildText(C, "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out _)))
                    categoryReference = categoryReference with { IsText = false };
                _series.Add(new Series(node, group, valueReference, categoryReference, sizeReference, nameReference, nameText));
            }
            if (_series.Count == 0) return "no series";
            return _series.Count > MaximumSeries ? $"more than {MaximumSeries} series" : null;
        }

        private static string? ReadCachedText(OfficeXmlNode cache) {
            string text = string.Join(" ", cache.Children(C, "pt").ToList().Select(point => point.ChildText(C, "v")));
            return text.Length == 0 ? null : text;
        }

        // Returns true and null for data without a source, such as a series without categories.
        private bool TryReadReference(OfficeXmlNode data, int sheetIndex, out Reference? reference) {
            reference = null;
            OfficeXmlNode source = data.Child(C, "numRef"), cache = source.Child(C, "numCache");
            bool isText = source.IsNone;
            if (isText) {
                source = data.Child(C, "strRef");
                cache = source.Child(C, "strCache");
            }
            if (source.IsNone) return data.IsNone || data.Child(C, "v").Exists;
            string formula = source.ChildText(C, "f") ?? string.Empty;
            if (!LegacyXlsFormulaEncoder.TryEncodeListSource(formula, _resources.Names, sheetIndex, out byte[] tokens, out _)) return false;
            // A chart refers to cells of a worksheet, as a cell (PtgRef3d) or an area (PtgArea3d).
            int kind = tokens.Length == 0 ? 0 : tokens[0] & 0x1f;
            if ((kind != 0x1a || tokens.Length != 7) && (kind != 0x1b || tokens.Length != 11)) return false;
            tokens[0] = (byte)(kind | 0x20);
            int Read(int offset) => tokens[offset] | tokens[offset + 1] << 8;
            if (Read(1) >= _resources.SheetCount) return false;
            int count = 1;
            if (kind == 0x1b) {
                int rows = Read(5) - Read(3) + 1, columns = (Read(9) & 0xff) - (Read(7) & 0xff) + 1;
                if (rows > 1 && columns > 1) return false;
                count = Math.Max(rows, columns);
            }
            reference = new Reference(tokens, count, cache, isText);
            return true;
        }

        private void WriteChart() {
            WriteRecord(0x0809, ChartBof);
            // Newer records may appear only after this one, which names the writing version (Office 2010) and the ranges of their ids.
            WriteRecord(0x0850, 0x0850, 0, 0x0e0e, 4, 0x0850, 0x085a, 0x0861, 0x0861, 0x086a, 0x086b, 0x089d, 0x08a6);
            WriteRecord(0x0014);
            WriteRecord(0x0015);
            WriteRecord(0x0083, 0);
            WriteRecord(0x0084, 0);
            // Page setup without printer settings, then: print the chart on the whole page, and not protected.
            WriteRecord(0x00a1, 0, 100, 1, 1, 1, 0x0004, 0, 0, 0x3333, 0x3333, 0x3333, 0x3fd3, 0x3333, 0x3333, 0x3333, 0x3fd3, 1);
            WriteRecord(0x0033, 3);
            WriteRecord(0x0012, 0);
            WriteRecord(0x1001, 0);

            using (var bounds = new MemoryStream()) {
                WriteUInt32(bounds, 0);
                WriteUInt32(bounds, 0);
                WriteUInt32(bounds, ToFixedPoint(_width));
                WriteUInt32(bounds, ToFixedPoint(_height));
                WriteRecord(0x1002, bounds.ToArray());
            }
            Begin();
            EnterBlock(SheetBlock);
            WriteRecord(0x00a0, 1, 1);
            WriteRecord(0x1064, 0, 1, 0, 1);
            WriteFrame(_chartSpace.Child(C, "spPr"), sizesItself: false, defaultFill: White, defaultLine: AutomaticLine, number: 2);
            for (int index = 0; index < _series.Count; index++) WriteSeries(_series[index], index);
            for (int index = 0; index < _extras.Count; index++) WriteExtra(_extras[index], _series.Count + index);
            OfficeChartBlankDisplay blanks = OfficeOpenXmlChartPlotSemantics.ReadBlankDisplay(_chart);
            // Series and plot area are laid out by the program; the positions below are only estimates.
            WriteRecord(0x1044, _chart.Child(C, "plotVisOnly") is var visible && visible.Exists && visible.BoolVal() == false ? 0x0019 : 0x001b,
                blanks == OfficeChartBlankDisplay.Zero ? 1 : blanks == OfficeChartBlankDisplay.Span ? 2 : 0);
            foreach (int kind in new[] { 2, 3 }) {
                WriteRecord(0x1024, kind);
                WriteText(ReadTextStyle(default, TextKind.Label), link: null);
            }

            bool hasSecondary = _groups.Any(group => group.IsSecondary);
            WriteRecord(0x1046, hasSecondary ? 2 : 1);
            WriteAxisGroup(isSecondary: false);
            if (hasSecondary) WriteAxisGroup(isSecondary: true);
            WritePlotLayout();
            WriteDataTable();
            WriteChartTitle();
            for (int index = 0; index < _series.Count; index++) WriteLabelText(_series[index], index);
            for (int index = 0; index < _extras.Count; index++) WriteTrendlineLabel(_extras[index], _series.Count + index);
            LeaveBlock();
            End();
            WriteCachedValues();
            WriteRecord(0x000a);
            ReportLostContent();
        }

        private void WriteAxisGroup(bool isSecondary) {
            Group first = _groups.First(group => group.IsSecondary == isSecondary);
            (int x, int y, int width, int height) = EstimatePlotArea();
            using (var parent = new MemoryStream()) {
                WriteUInt16(parent, (ushort)(isSecondary ? 1 : 0));
                // The part inside the axis labels.
                bool hasAxes = first.CategoryAxis.Exists;
                foreach (int value in hasAxes ? new[] { x + 160, y + 130, width - 170, height - 480 } : new[] { x, y, width, height }) WriteUInt32(parent, (uint)Math.Max(1, value));
                WriteRecord(0x1041, parent.ToArray());
            }
            Begin();
            WritePosition(2, 2, x, y, width, height);
            EnterBlock(AxisGroupBlock, 0, isSecondary ? 1 : 0);
            if (first.CategoryAxis.Exists) WriteAxes(first, isSecondary);
            if (first.IsSolid && (ReadFill(_plot.Child(C, "spPr"), null) != null || ReadLine(_plot.Child(C, "spPr"), null).Color != null)) Lose("fill and border behind a 3-D plot area");
            for (int index = 0; index < _groups.Count; index++) {
                if (_groups[index].IsSecondary == isSecondary) WriteGroup(_groups[index], index);
            }
            LeaveBlock();
            End();
        }

        // Follows every axis group.
        private void WritePlotLayout() {
            (int x, int y, int width, int height) = EstimatePlotArea();
            using var layout = new MemoryStream();
            WriteUInt16(layout, 0x08a7);
            layout.Write(new byte[10], 0, 10);
            // 1 stands for an automatic layout, which has no offsets of its own.
            WriteUInt32(layout, 1);
            WriteUInt16(layout, 0);
            foreach (int value in new[] { x, y, width, height }) WriteUInt16(layout, (ushort)value);
            layout.Write(new byte[42], 0, 42);
            OpenBlocks();
            WriteRecord(0x08a7, layout.ToArray());
        }

        // The place of the plot area with its axis labels, in 1/4000 of the chart: what the title and legend leave.
        private (int X, int Y, int Width, int Height) EstimatePlotArea() {
            int left = 40, top = 60, right = 3960, bottom = 3940;
            if (_chart.Child(C, "title").Exists || OfficeOpenXmlChartPlotSemantics.ReadAutomaticTitle(_chart, _series.Count == 1 ? _series[0].NameText : null) != null)
                top = (int)Math.Min(1000d, 24d / _height * 4000d);
            OfficeXmlNode legend = _chart.Child(C, "legend");
            if (legend.Exists && !IsOn(legend.Child(C, "overlay"))) {
                string position = legend.ChildVal(C, "legendPos") ?? "r";
                (int x, int y, int width, int height) = EstimateLegend(position);
                switch (position) {
                    case "l": left = Math.Min(x + width, 2000); break;
                    case "t": top = Math.Min(y + height, 2000); break;
                    case "b": bottom = Math.Max(y, 2000); break;
                    default: right = Math.Max(x, 2000); break;
                }
            }
            return (left, top, right - left, bottom - top);
        }

        private void WriteGroup(Group group, int index) {
            OfficeXmlNode node = group.Node;
            using (var format = new MemoryStream()) {
                format.Write(new byte[16], 0, 16);
                WriteUInt16(format, (ushort)(VariesColors(group) ? 1 : 0));
                WriteUInt16(format, checked((ushort)index));
                WriteRecord(0x1014, format.ToArray());
            }
            Begin();
            string? grouping = node.ChildVal(C, "grouping");
            bool isPercent = grouping == "percentStacked", isStacked = isPercent || grouping == "stacked";
            switch (group.Kind) {
                case "barChart":
                    // The format counts the space between bars, so bars that overlap have a negative number.
                    WriteRecord(0x1017, -(node.Child(C, "overlap").Int32Val() ?? 0), node.Child(C, "gapWidth").Int32Val() ?? 150,
                        (IsHorizontal(group) ? 1 : 0) | (isStacked ? 2 : 0) | (isPercent ? 4 : 0));
                    break;
                case "ofPieChart":
                    WriteSplitPie(node);
                    break;
                case "surfaceChart":
                    // Filled with light and shade, or a net of lines.
                    WriteRecord(0x103f, IsOn(node.Child(C, "wireframe")) ? 2 : 3);
                    break;
                case "lineChart" or "stockChart":
                    WriteRecord(0x1018, (isStacked ? 1 : 0) | (isPercent ? 2 : 0));
                    break;
                case "areaChart":
                    WriteRecord(0x101a, (isStacked ? 1 : 0) | (isPercent ? 2 : 0));
                    break;
                case "pieChart" or "doughnutChart":
                    // Excel takes the turn of a 3-D pie from here, other programs from the record of its view.
                    WriteRecord(0x1019, group.IsSolid ? (int)Math.Round(OfficeOpenXmlChartThreeD.Read(_plot, _scheme)?.Rotation ?? 0d) : node.Child(C, "firstSliceAng").Int32Val() ?? 0, group.Kind == "pieChart" ? 0 : node.Child(C, "holeSize").Int32Val() ?? 50,
                        ShowsLeaderLines(group) ? 2 : 0);
                    break;
                case "radarChart":
                    WriteRecord((ushort)(group.IsFilledRadar ? 0x1040 : 0x103e), group.CategoryAxis.ChildVal(C, "tickLblPos") == "none" ? 0 : 1, 0);
                    break;
                case "bubbleChart":
                    WriteRecord(0x101b, node.Child(C, "bubbleScale").Int32Val() ?? 100, node.ChildVal(C, "sizeRepresents") == "w" ? 2 : 1,
                        1 | (IsOn(node.Child(C, "showNegBubbles")) ? 2 : 0));
                    break;
                default:
                    WriteRecord(0x101b, 100, 1, 0);
                    break;
            }
            WriteRecord(0x1022, 0, 0, 0, 0, 0x000f);
            MemoryStream? view = group.IsSolid ? WriteView(group) : null;
            EnterBlock(ChartGroupBlock, 0, group.IsSecondary ? 1 : 0);
            if (index == 0) WriteLegend();
            WriteGroupLines(group);
            if (view?.Length > 0) {
                OpenBlocks();
                WriteRecord(0x089e, BuildTokens(0x37, view));
            }
            LeaveBlock();
            End();
        }

        private bool ShowsLeaderLines(Group group) =>
            _series.Any(series => _groups[series.Group] == group && IsOn(LabelsOf(series.Node).Child(C, "showLeaderLines")));

        // The bars between the first and last line, then the lines that connect the points of the group.
        private void WriteGroupLines(Group group) {
            (OfficeColor up, OfficeColor down, OfficeColor? outline) = OfficeOpenXmlChartAutomaticColors.ResolveUpDownBars(
                OfficeOpenXmlChartAutomaticColors.ReadStyle(_chartSpace), _scheme);
            OfficeXmlNode bars = group.Node.Child(C, "upDownBars");
            if (bars.Exists) {
                foreach (string name in new[] { "upBars", "downBars" }) {
                    OfficeXmlNode look = bars.Child(C, name).Child(C, "spPr");
                    WriteRecord(0x103d, Math.Max(0, Math.Min(bars.Child(C, "gapWidth").Int32Val() ?? 150, 500)));
                    Begin();
                    Line border = ReadLine(look, outline);
                    byte[] borderRecord = WriteLine(border), areaRecord = WriteArea(ReadFill(look, name == "upBars" ? up : down));
                    EnterBlock(DropBarBlock, 0, name == "upBars" ? 0 : 1);
                    WriteExactLine(0, border, borderRecord, areaRecord);
                    LeaveBlock();
                    End();
                }
            }
            var exact = new List<(int Context, Line Line, byte[] Record)>();
            Write("dropLines", 0, 0);
            Write("hiLowLines", 1, 1);
            Write("serLines", 2, 3);
            // Leader lines that look as usual need only the flag of the group.
            if (group.Kind != "ofPieChart" && ShowsLeaderLines(group) && _series.Where(series => _groups[series.Group] == group).Select(series => LabelsOf(series.Node).Child(C, "leaderLines"))
                    .FirstOrDefault(lines => lines.Exists) is var leaders && leaders.Exists) WriteStroke(leaders, 3, 2);
            if (group.Kind == "stockChart") {
                // Excel takes lines for a stock chart when the look that the series start from has neither lines nor markers.
                WriteRecord(0x1006, 0, 0, 0xfffd, 0);
                Begin();
                WriteRecord(0x105f, 0);
                WriteLine(new Line(null, 5, -1));
                WriteAutomaticArea();
                WriteRecord(0x100b, 0);
                WriteRecord(0x1009, 0, 0, 0, 0, 0, 0, 0x4d, 0x4d, 60, 0);
                End();
            }
            WriteGroupShape(group);
            foreach ((int context, Line line, byte[] record) in exact) WriteExactLine(context, line, record);

            void Write(string name, int id, int context) {
                if (group.Node.Child(C, name) is var lines && lines.Exists) WriteStroke(lines, id, context);
            }

            void WriteStroke(OfficeXmlNode lines, int id, int context) {
                WriteRecord(0x101c, id);
                Line line = ReadLine(lines.Child(C, "spPr"), Dark);
                exact.Add((context, line, WriteLine(line)));
            }
        }

        private OfficeOpenXmlChartLegendEntries? _legendEntries;

        private void WriteSeries(Series series, int index) {
            int count = series.Values.Count, categories = series.Categories?.Count ?? count;
            WriteRecord(0x1003, series.Categories?.IsText == false ? 1 : 3, 1, categories, count, 1, series.Sizes?.Count ?? 0);
            Begin();
            WriteDataSource(0, series.Name, series.NameText != null);
            if (series.NameText is { Length: > 0 } name) WriteRecord(0x100d, BuildText(name));
            WriteDataSource(1, series.Values, isText: false);
            WriteDataSource(2, series.Categories, isText: false);
            WriteDataSource(3, series.Sizes, isText: true);
            EnterBlock(SeriesBlock, 0, index);
            WriteSeriesFormat(series, index);
            WriteRecord(0x1045, series.Group);
            OfficeOpenXmlChartLegendEntries entries = _legendEntries ??= OfficeOpenXmlChartLegendEntries.Read(_chart);
            if (index == 0 && (entries.ListsBands || entries.ListsPoints)) WriteHiddenPoints();
            else if (entries.HidesSeries(series.Node.Child(C, "idx").UInt32Val() ?? 0U)) WriteRecord(0x1043, 0xffff, 1);
            LeaveBlock();
            End();
        }

        // Reference types: 0 generated by the program, 1 text or values of the chart itself, 2 cells.
        private void WriteDataSource(int id, Reference? reference, bool isText, ushort formatId = 0, bool hasOwnFormat = false) {
            byte[] tokens = reference?.Tokens ?? Array.Empty<byte>();
            using var stream = new MemoryStream();
            stream.WriteByte((byte)id);
            stream.WriteByte((byte)(reference != null ? 2 : isText ? 1 : 0));
            WriteUInt16(stream, (ushort)(hasOwnFormat ? 1 : 0));
            WriteUInt16(stream, formatId);
            WriteUInt16(stream, checked((ushort)tokens.Length));
            stream.Write(tokens, 0, tokens.Length);
            WriteRecord(0x1051, stream.ToArray());
        }

        // The values the chart was last drawn from, one column for each series and one row for each point.
        private void WriteCachedValues() {
            using (var dimensions = new MemoryStream()) {
                WriteUInt32(dimensions, 0);
                WriteUInt32(dimensions, checked((uint)_series.Select(series => Math.Max(Math.Max(series.Values.Count, series.Categories?.Count ?? 0), series.Sizes?.Count ?? 0))
                    .Concat(_extras.Select(extra => extra.Amounts?.Count ?? 0)).Max()));
                WriteUInt16(dimensions, 0);
                WriteUInt16(dimensions, checked((ushort)(_series.Count + _extras.Count)));
                WriteUInt16(dimensions, 0);
                WriteRecord(0x0200, dimensions.ToArray());
            }
            WriteRecord(0x1065, 2);
            for (int index = 0; index < _series.Count; index++) WriteCachedPoints(_series[index].Categories, index);
            WriteRecord(0x1065, 1);
            for (int index = 0; index < _series.Count; index++) WriteCachedPoints(_series[index].Values, index);
            for (int index = 0; index < _extras.Count; index++) WriteCachedPoints(_extras[index].Amounts, _series.Count + index);
            WriteRecord(0x1065, 3);
            for (int index = 0; index < _series.Count; index++) WriteCachedPoints(_series[index].Sizes, index);
        }

        private static double[] ReadNumbers(Reference reference) {
            var numbers = new double[reference.Count];
            foreach (OfficeXmlNode point in reference.Cache.Children(C, "pt")) {
                if (OfficeXmlViewValues.ParseUInt32(point.Attribute("idx")) is uint row && row < numbers.Length
                    && double.TryParse(point.ChildText(C, "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && !double.IsNaN(value)) numbers[row] = value;
            }
            return numbers;
        }

        private void WriteCachedPoints(Reference? reference, int series) {
            if (reference == null) return;
            foreach (OfficeXmlNode point in reference.Cache.Children(C, "pt")) {
                string text = point.ChildText(C, "v") ?? string.Empty;
                if (OfficeXmlViewValues.ParseUInt32(point.Attribute("idx")) is not uint row || row >= reference.Count) continue;
                using var stream = new MemoryStream();
                WriteUInt16(stream, checked((ushort)row));
                WriteUInt16(stream, checked((ushort)series));
                WriteUInt16(stream, 0);
                if (!reference.IsText && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
                    && !double.IsNaN(value) && !double.IsInfinity(value)) {
                    byte[] number = BitConverter.GetBytes(value);
                    stream.Write(number, 0, number.Length);
                    WriteRecord(0x0203, stream.ToArray());
                } else if (text.Length != 0) {
                    if (text.Length > MaximumTextLength) {
                        text = text.Substring(0, MaximumTextLength);
                        Lose($"text beyond {MaximumTextLength} characters in a label");
                    }
                    WriteUInt16(stream, (ushort)text.Length);
                    stream.WriteByte(1);
                    byte[] characters = System.Text.Encoding.Unicode.GetBytes(text);
                    stream.Write(characters, 0, characters.Length);
                    WriteRecord(0x0204, stream.ToArray());
                }
            }
        }

        private void ReportLostContent() {
            if (IsOn(_chartSpace.Child(C, "roundedCorners"))) Lose("rounded corners");
            foreach (OfficeXmlNode layout in new[] { _plot, _chart.Child(C, "title"), _chart.Child(C, "legend") }.Select(owner => owner.Child(C, "layout"))) {
                if (layout.Child(C, "manualLayout").FirstChild.Exists) Lose("own position of its title, legend or plot area");
            }
            if (IsOn(_chart.Child(C, "title").Child(C, "overlay")) || IsOn(_chart.Child(C, "legend").Child(C, "overlay"))) {
                Lose("title or legend over the plot area");
            }
        }

        private static uint ToFixedPoint(double points) => (uint)Math.Round(Math.Max(1d, Math.Min(points, 32000d)) * 65536d);

        private void WritePosition(int topLeft, int bottomRight, int x, int y, int width, int height) =>
            WriteRecord(0x104f, topLeft, bottomRight, x, 0, y, 0, width, 0, height, 0);

        private byte[] BuildText(string text) {
            if (text.Length > MaximumTextLength) {
                text = text.Substring(0, MaximumTextLength);
                Lose($"text beyond {MaximumTextLength} characters in a title or name");
            }
            byte[] characters = System.Text.Encoding.Unicode.GetBytes(text);
            return Combine(new byte[] { 0, 0, (byte)text.Length, 1 }, characters);
        }

        private void Begin() => WriteRecord(0x1033);

        private void End() => WriteRecord(0x1034);

        private void WriteRecord(ushort type, params int[] values) {
            using var payload = new MemoryStream();
            foreach (int value in values) WriteUInt16(payload, unchecked((ushort)value));
            WriteRecord(type, payload.ToArray());
        }

        private void WriteRecord(ushort type, byte[] payload) {
            WriteUInt16(_stream, type);
            WriteUInt16(_stream, checked((ushort)payload.Length));
            _stream.Write(payload, 0, payload.Length);
        }
    }
}
