using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Adds a native Excel chart from the shared OfficeIMO chart contract, including per-series combo kinds
        /// and primary or secondary axis assignments.
        /// </summary>
        /// <remarks>
        /// Funnel, waterfall, histogram, Pareto, box-and-whisker, treemap and sunburst charts are written in the Excel 2016
        /// chart format, with their data on the workbook's hidden chart data sheet. With
        /// <see cref="ExcelChartOptions.UseClassicChart"/>, histogram, Pareto, funnel and waterfall charts are instead
        /// calculated from the data's single series and written as classic charts that every version of Excel can edit and
        /// the PDF, HTML and image exports draw; <see cref="ExcelChartOptions"/> holds their settings.
        /// </remarks>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026 // The other AddChart overload takes a worksheet range, so no call is ambiguous.
        public ExcelChart AddChart(OfficeChartType type, OfficeChartData data, OfficeChartOptions? options = null) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(data);
            if (OfficeOpenXmlChartExWriter.IsChartExKind(type)
                && !(IsCalculatedChartType(type) && options is ExcelChartOptions { UseClassicChart: true })) {
                foreach (OfficeSeries series in data.Series) {
                    if (series.ChartType is { } own && own != type)
                        throw new NotSupportedException($"{type} charts cannot be mixed with other chart types, but series '{series.Name}' asks for {own}.");
                }
                return AddChartExChart(type, data, options);
            }
            if (IsCalculatedChartType(type)) {
                OfficeSeries source = SingleCalculatedSeries(type, data.Series, series => series.ChartType);
                if (source.PointExplosions != null)
                    throw new NotSupportedException("Point explosions require a pie or doughnut chart.");
                if (source.Totals is { Count: > 0 })
                    throw new NotSupportedException("A classic waterfall chart calculates its total. Set Waterfall.IncludeTotal, or leave out UseClassicChart to mark totals.");
                return AddCalculatedChart(type, data.Categories, source.Values,
                    source.Color.HasValue ? _excelDocument.ResolveColor(source.Color.Value)?.ToArgbHex() : null, options, source.ShowInLegend);
            }
            foreach (OfficeSeries series in data.Series) OfficeChartStyleBounds.ValidateLineWidth(series.Trendline?.Width, nameof(data));
            ExcelChartData excelData = ToExcelChartData(data, type);
            var placement = options as ExcelChartOptions;
            return PlaceChart(() => {
                ExcelChart chart = AddChart(excelData, placement?.Row ?? 1, placement?.Column ?? 1,
                    options?.Width, options?.Height, type, options?.Title);
                chart.ApplyAuthoredSeriesStyles(excelData.Series,
                    data.Series.Select(series => series.ShowInLegend).ToList(), data.Series);
                chart.ApplySharedPointStyles(data.Series);
                chart.ApplySharedPointExplosions(data.Series);
                chart.ApplySharedTrendlines(data.Series);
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
                OfficeChartType? chartType = item.ChartType ?? defaultKind;
                if (item.PointExplosions != null &&
                    chartType is not OfficeChartType.Pie and not OfficeChartType.Doughnut)
                    throw new NotSupportedException("Point explosions require a pie or doughnut chart.");
                OfficeChartAxisGroup axisGroup = item.AxisGroup == OfficeChartAxisGroup.Secondary
                    ? OfficeChartAxisGroup.Secondary
                    : OfficeChartAxisGroup.Primary;
                OfficeChartType? authoredType = keepChartType ? item.ChartType : chartType;
                ExcelChartSeries mapped = item.XValues == null
                    ? new ExcelChartSeries(item.Name, item.Values, authoredType, axisGroup,
                        ResolveColor(item.Color))
                    : new ExcelChartSeries(item.Name, item.Values, item.XValues, authoredType, axisGroup,
                        ResolveColor(item.Color));
                mapped = mapped.WithImageExportStyle(
                    ResolveColor(item.Color), item.StrokeWidth?.ToPoints(), item.StrokeDashStyle,
                    item.PointColors?.Select(ResolveColor).ToList(), item.ResolveMarkerVisibility(item.ChartType ?? defaultKind, OfficeTheme.Default),
                    item.ConnectLine, item.MarkerSize, item.ResolveMarkerShape(item.ChartType ?? defaultKind, OfficeTheme.Default), ResolveColor(item.MarkerOutlineColor),
                    item.MarkerOutlineWidth?.ToPoints()).WithSeriesStyle(item.SeriesStyle)
                    .WithPointStyles(item.PointStyles).WithPointExplosions(item.PointExplosions);
                series.Add(mapped);
            }
            return new ExcelChartData(data.Categories, series);
        }

    }
}
