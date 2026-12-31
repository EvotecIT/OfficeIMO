using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Projection;

internal sealed partial class LegacyXlsEditableChart {
    /// <summary>Adds the chart to a worksheet.</summary>
    internal ExcelChart Write(ExcelSheet sheet, LegacyXlsWorkbook workbook) {
        ExcelChart chart = sheet.AddChart(_type, ExcelChartDataRange.From(_ranges), _options);
        if (_sources != null) for (int index = 0; index < _series.Length; index++) chart.SetLegacySources(index, _sources[index]);
        chart.ApplyLegacyChartMetadata(_series.Select(series => series.NameFormula).ToArray(), _properties, _legend.HasValue,
            _series.Select(series => series.CountsCategories).ToArray());
        if (_legend.HasValue) chart.SetLegend(_legend, overlay: false);

        if (workbook.Uses1904DateSystem) chart.SetLegacy1904Dates();
        for (int index = 0; index < _series.Length; index++) WriteSeries(chart, index, _series[index]);
        foreach (Group group in _series.Select(series => series.Group!).Distinct()) WriteGroup(chart, group);
        for (int index = 0; index < _series.Length; index++) WriteLabels(chart, index, _series[index]);
        var hiddenTrendlines = new HashSet<(int, int)>();
        foreach (var extra in _all.Where(item => item.Parent is > 0).GroupBy(item => item.Parent!.Value - 1)) {
            int index = extra.Key < _all.Count ? Array.IndexOf(_series, _all[extra.Key]) : -1;
            if (index < 0) continue; // Its series is left out as well.
            int place = 0;
            foreach (Series item in extra.Where(item => item.Trendline != null)) {
                if (!WriteTrendline(chart, index, item)) continue;
                if (item.HiddenEntries.Contains(0xffff)) hiddenTrendlines.Add((index, place));
                place++;
            }
            foreach (var bars in extra.Where(item => item.ErrorBars != null).GroupBy(item => item.ErrorBars!.Direction is 1 or 2)) WriteErrorBars(chart, index, bars.Key, bars.ToArray());
        }

        // Only a chart with one series is titled by itself, with the name of the series.
        if (_hasAutomaticTitle && _series.Length == 1) chart.SetLegacyAutomaticTitle();
        foreach (var entry in _axisTitles) {
            if (entry.Key.Item2 == 0) chart.SetCategoryAxisTitle(entry.Value, entry.Key.Item1);
            else if (entry.Key.Item2 == 1) chart.SetValueAxisTitle(entry.Value, entry.Key.Item1);
            else chart.SetLegacySeriesAxisTitle(entry.Value);
        }
        foreach (var entry in _axes) WriteAxis(chart, workbook, entry.Key.Item1, entry.Key.Item2, entry.Value);
        if (_series[0].Group!.ThreeD is { } view) chart.ApplyLegacyView(view, _series[0].Group!, IsSurface(_type));
        if (IsSurface(_type)) chart.SetLegacyBands(_series.OrderBy(series => series.Index).First().PointLooks);
        if (_dataTable != null && !chart.SetLegacyDataTable(_dataTable, _tableLook.Border)) Lose("its data table, which this kind of chart cannot show");
        chart.ApplyLegacyTextLooks(workbook, _textLook, _titleLook, _legendText, _axes);
        chart.ApplyLegacyAxes(_axes);
        if (_type == OfficeChartType.Radar && _series[0].Group!.Kind?.RadarLabels == false) chart.SetCategoryAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.None);
        chart.ApplyLegacyAreas(_chartArea, _plotArea, _legendLook);
        foreach (var entry in _axes) {
            if (entry.Key.Item2 == 0 && entry.Value.Dates is { DateAxis: true } dates && !IsXY && !chart.SetLegacyDateAxis(entry.Key.Item1, dates))
                Lose("the limits of its date axis, which are counted in years");
        }
        if (!InPlotOrder()) chart.SetLegacySeriesOrder(_series.Select((item, index) => (Index: index, item)).OrderBy(entry => entry.item.Group!.Order)
            .ThenBy(entry => entry.item.Order ?? entry.item.Index).Select(entry => entry.Index).ToArray());
        chart.HideLegacyLegendEntries(_series.SelectMany(series => series.HiddenEntries).Where(entry => entry != 0xffff).Distinct().ToArray(),
            new HashSet<int>(Enumerable.Range(0, _series.Length).Where(index => _series[index].HiddenEntries.Contains(0xffff))), hiddenTrendlines);
        return chart;
    }

    private static bool HasLines(OfficeChartType type) => type is OfficeChartType.Scatter or OfficeChartType.Radar or OfficeChartType.Stock
        or OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100;

    private void WriteSeries(ExcelChart chart, int index, Series series) {
        OfficeChartType type = series.Group!.Type!.Value;
        if (HasLines(type) && series.Group.Kind?.RecordType != 0x1040) {
            // The authoring model draws no lines in a stock chart; a file can.
            if (type == OfficeChartType.Stock && series.Line.Line is not { Style: 5 }) chart.ClearLegacySeriesLook(index, series.Marker is not { MarkerType: 0 });
            if (series.Line.Line is { Style: 5 }) chart.SetSeriesNoFill(index);
            else if (series.Line.Line is { Automatic: false } stroke && OfficeColor.TryParse(stroke.RgbHex, out OfficeColor lineColor))
                chart.SetSeriesLineColor(index, lineColor, series.Line.Width).SetLegacySeriesDash(index, stroke.Style);
            if (series.Marker is { MarkerType: 0 }) chart.SetSeriesMarker(index, OfficeChartMarkerShape.None);
            // A stock chart in .xlsx shows no marker without a shape.
            else if (type == OfficeChartType.Stock && series.Marker is not { Automatic: false })
                chart.SetSeriesMarker(index, OfficeOpenXmlChartAutomaticColors.ResolveMarker((uint)index));
            if (series.Marker is { MarkerType: not 0 } marker) chart.SetLegacyMarker(index, marker, MarkerShape(marker.MarkerType), series.MarkerBorderWidth);
            if (series.Smooth && type != OfficeChartType.Radar) chart.SetSeriesSmooth(index);
        } else if (!IsSurface(type) && series.HasNoFill) {
            chart.SetSeriesNoFill(index, noLine: series.Line.Line is { Style: 5 });
        } else if (!IsSurface(type) && OfficeColor.TryParse(series.Color, out OfficeColor color)) {
            chart.SetSeriesFillColor(index, color);
        }
        // Without a fill the border is all that shows of a series, so an automatic one is stated too.
        if (!HasLines(type) && !IsSurface(type) && series.Line.Line is { Style: not 5 } border && (!border.Automatic || series.HasNoFill) && OfficeColor.TryParse(border.RgbHex, out OfficeColor borderColor))
            chart.SetSeriesLineColor(index, borderColor, series.Line.Width).SetLegacySeriesDash(index, border.Style);
        if (IsRound(type) || type is >= OfficeChartType.ColumnClustered and <= OfficeChartType.BarStacked100 or OfficeChartType.Bubble
                or >= OfficeChartType.Column3DClustered and <= OfficeChartType.Bar3DStacked100) {
            chart.SetLegacyPoints(index, series);
        }
        if (series.BarShape is var shape && shape != _series.First(item => item.Group == series.Group).BarShape
            && type is >= OfficeChartType.Column3DClustered and <= OfficeChartType.Bar3DStacked100) chart.SetLegacySeriesShape(index, shape);
        if (IsRound(type)) chart.SetLegacyExplosions(index, series.Explosion, series.PointExplosions);
        if (type == OfficeChartType.Bubble && series.SolidBubbles) chart.SetLegacySeriesFlag(index, "bubble3D");
    }

    private static bool IsRound(OfficeChartType type) => type is OfficeChartType.Pie or OfficeChartType.Pie3D or OfficeChartType.Doughnut
        or OfficeChartType.PieOfPie or OfficeChartType.BarOfPie;

    private void WriteGroup(ExcelChart chart, Group group) {
        int index = Array.FindIndex(_series, series => series.Group == group);
        chart.ApplyLegacyGroup(index, group, _series.Where(series => series.Group == group).ToArray());
        if (group.Kind?.BopPopOptions is { AutomaticSplit: false, Split: 3 } && group.Split == null) Lose("which slices of it stand in the second plot");
    }

    private void WriteLabels(ExcelChart chart, int index, Series series) {
        series.Group!.Lines.TryGetValue(3, out Stroke? leader);
        bool shown = series.LabelKey || series.Labels is { } labels && ShowsLabels(labels);
        if (shown) {
            OfficeChartDataLabelTemplate template = Labels(series.Labels ?? new LegacyXlsChartAttachedLabel(0), series.LabelPosition, series.LabelKey, series);
            if (series.Group.Type is OfficeChartType.Pie or OfficeChartType.Pie3D && (leader != null || series.Group.Kind?.PieLeaderLines == true)) {
                template.ShowLeaderLines = true;
                if (leader is { Line: { Automatic: false, Style: not 5 } } && OfficeColor.TryParse(leader.Line.RgbHex, out OfficeColor color)) {
                    template.LeaderLineColor = color;
                    template.LeaderLineWidth = leader.Width;
                }
            }
            chart.SetSeriesDataLabels(index, template);
        }
        foreach (var point in series.PointLabels) {
            PointLabel own = point.Value;
            bool visible = !own.Deleted && (own.Text != null || own.Key || (own.Shows is { } shows ? ShowsLabels(shows) : shown));
            if (!visible) {
                if (shown) chart.DeleteLegacyLabel(index, point.Key);
                continue;
            }
            if (own.Shows == null && own.Position == 0 && own.Text == null && !own.Key) continue;
            // A label with its own words needs a part to stand for, which the words replace.
            bool isKeyOnly = own.Key && own.Shows == null && own.Text == null;
            LegacyXlsChartAttachedLabel? parts = own.Shows ?? series.Labels;
            if (isKeyOnly || parts == null || !ShowsLabels(parts)) parts = new LegacyXlsChartAttachedLabel((ushort)(isKeyOnly ? 0 : 1));
            chart.SetSeriesDataLabels(index, point.Key, Labels(parts, own.Position, own.Key, series));
            if (own.Text != null) chart.SetLegacyLabelText(index, point.Key, own.Text);
        }
    }

    private static OfficeChartDataLabelTemplate Labels(LegacyXlsChartAttachedLabel labels, byte position, bool key, Series series) {
        OfficeChartDataLabelTemplate template = ExcelChart.ExplicitLabels(showValue: labels.ShowValue,
            showCategoryName: labels.ShowLabel || labels.ShowLabelAndPercent, showSeriesName: labels.ShowSeriesName, showLegendKey: key,
            showPercent: labels.ShowPercent || labels.ShowLabelAndPercent);
        template.ShowBubbleSize = labels.ShowBubbleSizes;
        template.Separator = labels.Separator;
        OfficeChartDataLabelPosition? place = position switch {
            1 => OfficeChartDataLabelPosition.OutsideEnd,
            2 => OfficeChartDataLabelPosition.InsideEnd,
            3 => OfficeChartDataLabelPosition.Center,
            4 => OfficeChartDataLabelPosition.InsideBase,
            5 => OfficeChartDataLabelPosition.Top,
            6 => OfficeChartDataLabelPosition.Bottom,
            7 => OfficeChartDataLabelPosition.Left,
            8 => OfficeChartDataLabelPosition.Right,
            9 => OfficeChartDataLabelPosition.BestFit,
            _ => null
        };
        // Excel refuses a file that names a place its kind of chart does not have.
        bool fits = place != null && series.Group!.Type!.Value switch {
            OfficeChartType.ColumnClustered or OfficeChartType.BarClustered => position is >= 1 and <= 4,
            OfficeChartType.ColumnStacked or OfficeChartType.ColumnStacked100 or OfficeChartType.BarStacked or OfficeChartType.BarStacked100 => position is >= 2 and <= 4,
            OfficeChartType.Pie or OfficeChartType.Pie3D or OfficeChartType.PieOfPie or OfficeChartType.BarOfPie => position is >= 1 and <= 3 or 9,
            OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100 or OfficeChartType.Stock
                or OfficeChartType.Scatter or OfficeChartType.Bubble => position is 3 or >= 5 and <= 8,
            _ => false
        };
        if (fits) template.Position = place;
        return template;
    }

    private bool WriteTrendline(ExcelChart chart, int index, Series item) {
        LegacyXlsChartTrendline trend = item.Trendline!;
        OfficeChartTrendlineType? kind = trend.Kind switch {
            0 when trend.OrderOrPeriod <= 1 => OfficeChartTrendlineType.Linear,
            0 when trend.OrderOrPeriod <= 6 => OfficeChartTrendlineType.Polynomial,
            1 => OfficeChartTrendlineType.Exponential,
            2 => OfficeChartTrendlineType.Logarithmic,
            3 => OfficeChartTrendlineType.Power,
            4 when trend.OrderOrPeriod >= 2 => OfficeChartTrendlineType.MovingAverage,
            _ => null
        };
        if (kind is { } known && chart.AddLegacyTrendline(index, known, trend, item.Name, item.Line)) return true;
        Lose($"a trendline of the series '{SeriesName(index)}'");
        return false;
    }

    private string SeriesName(int index) => string.IsNullOrWhiteSpace(_series[index].Name) ? "Series " + (index + 1) : _series[index].Name!;

    // The file holds the bars above and below a value as two; the model as one with a common kind.
    private void WriteErrorBars(ExcelChart chart, int index, bool horizontal, Series[] bars) {
        Series? plus = bars.FirstOrDefault(item => item.ErrorBars!.Direction is 1 or 3), minus = bars.FirstOrDefault(item => item.ErrorBars!.Direction is 2 or 4);
        Series main = plus ?? minus!;
        LegacyXlsChartErrorBarOptions options = main.ErrorBars!;
        if (plus != null && minus != null && (minus.ErrorBars!.ValueSource != options.ValueSource
                || options.ValueSource is 1 or 2 or 3 && minus.ErrorBars.Value != options.Value)) {
            Lose($"the lower error bars of the series '{SeriesName(index)}', which differ from the upper ones");
            minus = null;
        } else if (plus != null && minus != null && minus.ErrorBars!.HasTeeTop != options.HasTeeTop) {
            Lose($"the ends of the lower error bars of the series '{SeriesName(index)}', which differ from the upper ones");
        }
        OfficeChartErrorBarValueType? source = options.ValueSource switch {
            1 => OfficeChartErrorBarValueType.Percentage,
            2 => OfficeChartErrorBarValueType.Fixed,
            3 => OfficeChartErrorBarValueType.StandardDeviation,
            4 => OfficeChartErrorBarValueType.Custom,
            5 => OfficeChartErrorBarValueType.StandardError,
            _ => null
        };
        bool written = false;
        if (source is { } type) {
            bool custom = type == OfficeChartErrorBarValueType.Custom;
            foreach (bool linked in custom ? new[] { true, false } : new[] { false }) {
                OfficeColor? color = main.Line.Line is { Automatic: false, Style: not 5 } line && OfficeColor.TryParse(line.RgbHex, out OfficeColor parsed) ? parsed : null;
                try {
                    chart.SetSeriesErrorBars(index, new OfficeChartErrorBars(type, custom || type == OfficeChartErrorBarValueType.StandardError ? 0D : Math.Abs(options.Value),
                        plus != null && minus != null ? OfficeChartErrorBarType.Both : plus != null ? OfficeChartErrorBarType.Plus : OfficeChartErrorBarType.Minus,
                        options.HasTeeTop, horizontal, custom && plus != null ? CachedNumbers(1, plus.Index) : null, custom && minus != null ? CachedNumbers(1, minus.Index) : null,
                        color, color == null ? null : main.Line.Width?.ToPoints(), plusReference: linked ? plus?.Values : null, minusReference: linked ? minus?.Values : null));
                    chart.SetLegacyErrorBarLook(index, horizontal, main.Line);
                    written = true;
                    break;
                } catch (ArgumentException) {
                    // Amounts that no longer resolve to cells keep the numbers the chart last showed.
                } catch (InvalidOperationException) {
                    break;
                }
            }
        }
        if (!written) Lose($"the error bars of the series '{SeriesName(index)}'");
    }

    private void WriteAxis(ExcelChart chart, LegacyXlsWorkbook workbook, OfficeChartAxisGroup group, ushort axis, Axis look) {
        if (axis == 0 && !IsXY && look.Categories is { Reversed: true }) chart.SetCategoryAxisReverseOrder(true, group);
        if (axis <= 1 && look.NumberFormat is ushort id && id != 0
            && (workbook.NumberFormats.FirstOrDefault(format => format.FormatId == id)?.FormatCode ?? (BiffBuiltInNumberFormat.TryGetCode(id, out string? standard) ? standard : null)) is { Length: > 0 } code)
            chart.SetLegacyAxisNumberFormat(group, axis, code);
        if (look.Values is not { } value) return;
        bool log = value.LogarithmicScale;
        double? minimum = value.AutoMinimum ? null : Scaled(value.Minimum), maximum = value.AutoMaximum ? null : Scaled(value.Maximum);
        double? majorUnit = value.AutoMajorUnit || !log && !(value.MajorUnit > 0) ? null : Scaled(value.MajorUnit), minorUnit = value.AutoMinorUnit || !log && !(value.MinorUnit > 0) ? null : Scaled(value.MinorUnit);
        if (minimum >= maximum) minimum = maximum = null;
        double? logarithm = log ? look.LogarithmBase ?? 10D : null;
        if (IsXY) {
            if (group == OfficeChartAxisGroup.Secondary) {
                if (log || value.Reversed || (minimum ?? maximum ?? majorUnit ?? minorUnit) != null) Lose("the limits, units and order of its secondary axes");
                return;
            }
            if (axis == 0) chart.SetScatterXAxisScale(minimum, maximum, majorUnit, minorUnit, value.Reversed, log ? true : null, logarithm);
            else chart.SetScatterYAxisScale(minimum, maximum, majorUnit, minorUnit, value.Reversed, log ? true : null, logarithm);
        } else if (axis == 1) {
            chart.SetValueAxisScale(minimum, maximum, majorUnit, minorUnit, logarithm, value.Reversed, group, log ? true : null);
        }

        double? Scaled(double number) => Limit(value, number);
    }

    /// <summary>A number of a value axis. A logarithmic axis holds the power of ten of each.</summary>
    internal static double? Limit(LegacyXlsChartValueRange range, double number) {
        if (range.LogarithmicScale) number = Math.Pow(10D, number);
        return IsFinite(number) && !(range.LogarithmicScale && number == 0D) ? number : null;
    }

    /// <summary>Whether each chart group plots its series in record order, which the projection keeps.</summary>
    private bool InPlotOrder() {
        foreach (var group in _series.GroupBy(item => item.Group)) {
            int previous = -1;
            foreach (Series item in group) {
                if (item.Order is not ushort order) continue;
                if (order <= previous) return false;
                previous = order;
            }
        }
        return true;
    }
}
