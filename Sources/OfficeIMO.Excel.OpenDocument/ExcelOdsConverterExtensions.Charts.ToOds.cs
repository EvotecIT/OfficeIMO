using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private static int ConvertExcelCharts(ExcelDocument source, OdsDocument target,
        ExcelOdsExportOptions options,
        Dictionary<string, HashSet<(int Row, int Column)>> convertedCellsBySheet,
        ref long materializedCells, ref bool truncated, out int sourceChartFrames,
        Dictionary<string, int> omitted, ref int replacedTexts, ref int changedBarShapes, ref int changedBubbleSizes) {
        int converted = 0;
        sourceChartFrames = 0;
        // Many charts can show the same cells, so their points share one budget.
        long chartCellsLeft = options.MaxCells;
        foreach (ExcelSheet sourceSheet in source.Sheets) {
            ExcelChart[] charts = sourceSheet.ClassicCharts.ToArray();
            sourceChartFrames += charts.Length;
            OdsSheet? targetSheet = target.GetSheet(sourceSheet.Name);
            if (targetSheet == null || !convertedCellsBySheet.TryGetValue(sourceSheet.Name,
                    out HashSet<(int Row, int Column)>? anchorCells)) continue;
            foreach (ExcelChart chart in charts) {
                void Omit(string reason) => omitted[reason] = omitted.TryGetValue(reason, out int count) ? count + 1 : 1;
                try {
                    if (chart.IsPivotChart) { Omit(ChartPivotReason); continue; }
                    if (chart.HasAbsoluteAnchor) { Omit(ChartPlacementReason); continue; }
                    OfficeChartType type = chart.ChartType;
                    if (chart.CombinesUntypedKinds) { Omit(ChartKindsReason); continue; }
                    bool bubble = type == OfficeChartType.Bubble;
                    if (!bubble && !OdsSheet.IsSupportedChartType(type)) { Omit(ChartTypeReason); continue; }
                    if (!TryReadSeriesRanges(chart, type, source, target, convertedCellsBySheet, out ChartSeriesRanges[] ranges)
                        || type is OfficeChartType.Pie or OfficeChartType.Pie3D && ranges.Length != 1
                        || type == OfficeChartType.Stock && ranges.Length is not (3 or 4)) { Omit(ChartSourceReason); continue; }
                    long chartCells = CountCells(ranges);
                    if (chartCells > chartCellsLeft) { truncated = true; continue; }
                    chartCellsLeft -= chartCells;
                    if (!ArePresent(ranges)) { Omit(ChartSourceReason); continue; }
                    if (!chart.TryGetSnapshot(out ExcelChartInfo snapshot)) { Omit(ChartUnreadableReason); continue; }
                    IReadOnlyList<ExcelChartSeries> sourceSeries = snapshot.SourceData.Series;
                    OdsChartSeries[] series;
                    OfficeChartType plotType;
                    ExcelChartDepthForm depth;
                    if (bubble) {
                        if (sourceSeries.Any(static item => item.PointStyles?.Any(static style => style != null) == true)) {
                            Omit(ChartAppearanceReason);
                            continue;
                        }
                        if (!TryPlanBubbleSeries(ranges, sourceSeries, out series)) { Omit(ChartSourceReason); continue; }
                        plotType = type;
                        depth = new ExcelChartDepthForm(false, "box");
                    } else {
                        if (snapshot.SourceData.Categories.Count != ranges[0].Categories.Count || sourceSeries.Count != ranges.Length) {
                            Omit(ChartSourceReason);
                            continue;
                        }
                        if (PlanCombinedChart(type, sourceSeries, out plotType,
                            out (OfficeChartType? Kind, bool Secondary)[] plan) is string combination) { Omit(combination); continue; }
                        depth = chart.ReadDepthForm();
                        if (depth.BarShape == null || Enumerable.Range(0, plan.Length).Any(index =>
                                !OdsSheet.TakesPointStyles(plan[index].Kind ?? plotType) && sourceSeries[index].PointStyles?.Any(static style => style != null) == true
                                || sourceSeries[index].PointExplosions?.Any(static offset => offset != 0) == true)) {
                            Omit(ChartAppearanceReason);
                            continue;
                        }
                        bool scatter = type == OfficeChartType.Scatter;
                        if (Enumerable.Range(0, ranges.Length).Any(index => !HoldsSeries(ranges[index], sourceSeries[index], scatter))) {
                            Omit(ChartSourceReason);
                            continue;
                        }
                        series = ranges.Select((item, index) => new OdsChartSeries(item.Values.Address, item.Name!.Value.CellAddress, null,
                                domainAddress: scatter ? item.Categories.Address : null)
                            .WithPointStyles(OdsSheet.TakesPointStyles(plan[index].Kind ?? plotType) ? sourceSeries[index].PointStyles : null)
                            .WithLines(sourceSeries[index].ConnectLine != false, sourceSeries[index].ShowMarkers != false)
                            .WithKind(plan[index].Kind, plan[index].Secondary)).ToArray();
                    }
                    string categories = bubble ? series[0].ValuesAddress : ranges[0].Categories.Address;
                    if (snapshot.RowIndex < 1 || snapshot.ColumnIndex < 1
                        || snapshot.RowIndex > options.MaxRows || snapshot.ColumnIndex > options.MaxColumns
                        || snapshot.OffsetX.ToPixels() < 0 || snapshot.OffsetY.ToPixels() < 0
                        || snapshot.Width.ToPixels() < 1 || snapshot.Height.ToPixels() < 1
                        || snapshot.Width.ToPixels() > 2000 || snapshot.Height.ToPixels() > 2000) { Omit(ChartPlacementReason); continue; }
                    if (snapshot.Title?.Length > 32767) { Omit(ChartUnreadableReason); continue; }
                    string? title = OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(snapshot.Title);
                    string? name = OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(snapshot.Name);
                    // Looking at the anchor creates its cell, so this comes after the checks of the chart.
                    var coordinate = (snapshot.RowIndex, snapshot.ColumnIndex);
                    if (!anchorCells.Contains(coordinate) && materializedCells >= options.MaxCells) {
                        truncated = true;
                        continue;
                    }
                    OdsCell anchor = targetSheet.Cell(snapshot.RowIndex - 1L, snapshot.ColumnIndex - 1L);
                    if (anchorCells.Add(coordinate)) materializedCells++;
                    if (anchor.IsCovered) { Omit(ChartPlacementReason); continue; }
                    // Excel counts with the clock from the top, ODF against it from the right.
                    int slice = type is OfficeChartType.Pie or OfficeChartType.Pie3D or OfficeChartType.Doughnut ? chart.SliceAngle % 360 : 0;
                    targetSheet.AddChart(plotType, categories, series,
                        snapshot.RowIndex - 1L, snapshot.ColumnIndex - 1L,
                        new OfficeRect(snapshot.OffsetX, snapshot.OffsetY, snapshot.Width, snapshot.Height),
                        title, name, new OdsChartForm(depth.IsDeep, ToOdfSolidType(depth.BarShape),
                            bubble ? null : ToOdfEmptyCells(chart.BlankDisplay, plotType), type == OfficeChartType.Stock && chart.HasUpDownBars,
                            slice == 0 ? null : (450 - slice) % 360, type == OfficeChartType.Doughnut ? snapshot.RadialLayout.DoughnutHolePercent : null));
                    if (bubble && (snapshot.BubbleSizeMode != OfficeChartBubbleSizeMode.Area || snapshot.ShowNegativeBubbles
                        || snapshot.BubbleScalePercent != 100D)) changedBubbleSizes++;
                    if (depth.BarShape is "coneToMax" or "pyramidToMax") changedBarShapes++;
                    if (!string.Equals(title, snapshot.Title, StringComparison.Ordinal)) replacedTexts++;
                    if (!string.Equals(name, snapshot.Name, StringComparison.Ordinal)) replacedTexts++;
                    converted++;
                } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or
                    InvalidCastException or ArgumentException or KeyNotFoundException or InvalidDataException or System.Xml.XmlException) {
                    // A malformed drawing relationship or chart part is an unsupported chart,
                    // not a failure of the whole workbook conversion.
                    Omit(ChartUnreadableReason);
                }
            }
        }
        return converted;
    }

    /// <summary>Names what ODF does with empty value cells, unless the chart type already does it by default.</summary>
    private static string? ToOdfEmptyCells(OfficeChartBlankDisplay display, OfficeChartType type) => display switch {
        OfficeChartBlankDisplay.Zero => "use-zero",
        OfficeChartBlankDisplay.Span => type == OfficeChartType.Scatter ? null : "ignore",
        _ => type == OfficeChartType.Scatter ? "leave-gap" : null
    };
}
