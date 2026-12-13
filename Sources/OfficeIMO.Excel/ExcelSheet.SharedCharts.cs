using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Adds a native Excel chart from the shared OfficeIMO chart contract, including per-series combo kinds
        /// and primary or secondary axis assignments.
        /// </summary>
        /// <remarks>
        /// Histogram, Pareto, funnel and waterfall charts are calculated from the data's single series and written as classic
        /// charts that every version of Excel can edit. <see cref="ExcelChartOptions"/> holds their settings. A histogram
        /// counts the series values and ignores the categories. Pass an <see cref="ExcelModernChartType"/> for the charts
        /// introduced in Excel 2016.
        /// </remarks>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026 // The other AddChart overload takes a worksheet range, so no call is ambiguous.
        public ExcelChart AddChart(OfficeChartType type, OfficeChartData data, OfficeChartOptions? options = null) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(data);
            if (IsCalculatedChartType(type)) {
                OfficeSeries source = SingleCalculatedSeries(type, data.Series, series => series.RenderKind);
                if (source.PointExplosions != null)
                    throw new NotSupportedException("Point explosions require a pie or doughnut chart.");
                return AddCalculatedChart(type, data.Categories, source.Values,
                    source.Color.HasValue ? _excelDocument.ResolveColor(source.Color.Value)?.ToArgbHex() : null, options, source.ShowInLegend);
            }
            ExcelChartData excelData = ToExcelChartData(data, type);
            var placement = options as ExcelChartOptions;
            return PlaceChart(() => {
                ExcelChart chart = AddChart(excelData, placement?.Row ?? 1, placement?.Column ?? 1,
                    options?.Width, options?.Height, type, options?.Title);
                chart.ApplyAuthoredSeriesStyles(excelData.Series,
                    data.Series.Select(series => series.ShowInLegend).ToList(), data.Series);
                chart.ApplySharedPointStyles(data.Series);
                chart.ApplySharedPointExplosions(data.Series);
                return chart;
            }, options);
        }

        /// <summary>Resolves shared chart data against this workbook's theme.</summary>
        /// <param name="data">The shared data.</param>
        /// <param name="defaultKind">The chart's type, used by series without their own.</param>
        /// <param name="keepChartType">Leaves a series without its own type untyped, so data written into an existing chart keeps the type there.</param>
        internal ExcelChartData ToExcelChartData(OfficeChartData data, OfficeChartType defaultKind, bool keepChartType = false) {
            string? ResolveColor(OfficeColor? color) => color.HasValue
                ? _excelDocument.ResolveColor(color.Value)?.ToArgbHex() : null;
            var series = new List<ExcelChartSeries>(data.Series.Count);
            foreach (OfficeSeries item in data.Series) {
                OfficeChartType? chartType = item.RenderKind ?? defaultKind;
                if (item.PointExplosions != null &&
                    chartType is not OfficeChartType.Pie and not OfficeChartType.Doughnut)
                    throw new NotSupportedException("Point explosions require a pie or doughnut chart.");
                OfficeChartAxisGroup axisGroup = item.AxisGroup == OfficeChartAxisGroup.Secondary
                    ? OfficeChartAxisGroup.Secondary
                    : OfficeChartAxisGroup.Primary;
                OfficeChartType? authoredType = keepChartType ? item.RenderKind : chartType;
                ExcelChartSeries mapped = item.XValues == null
                    ? new ExcelChartSeries(item.Name, item.Values, authoredType, axisGroup,
                        ResolveColor(item.Color))
                    : new ExcelChartSeries(item.Name, item.Values, item.XValues, authoredType, axisGroup,
                        ResolveColor(item.Color));
                mapped = mapped.WithImageExportStyle(
                    ResolveColor(item.Color), item.StrokeWidth?.ToPoints(), item.StrokeDashStyle,
                    item.PointColors?.Select(ResolveColor).ToList(), item.ResolveMarkerVisibility(item.RenderKind ?? defaultKind, OfficeTheme.Default),
                    item.ConnectLine, item.MarkerSize, item.ResolveMarkerShape(item.RenderKind ?? defaultKind, OfficeTheme.Default), ResolveColor(item.MarkerOutlineColor),
                    item.MarkerOutlineWidth?.ToPoints()).WithSeriesStyle(item.SeriesStyle)
                    .WithPointStyles(item.PointStyles).WithPointExplosions(item.PointExplosions);
                series.Add(mapped);
            }
            return new ExcelChartData(data.Categories, series);
        }

    }
}
