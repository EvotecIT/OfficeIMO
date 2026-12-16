using System.Data;

namespace OfficeIMO.Excel.Reports {
    /// <summary>
    /// Business report presets for worksheets: KPI, trend, variance and contribution charts, dashboards and subtotal
    /// summaries. Each preset is built on the general chart, table and outline APIs of <see cref="ExcelSheet"/>.
    /// </summary>
    public static class ExcelReportExtensions {
        /// <summary>Applies a dashboard preset's style, legend and data labels to an existing chart.</summary>
        /// <remarks>The chart's data, family and placement are kept. Style overrides use the same values as
        /// <see cref="AddDashboardChart"/>. Excel 2016 charts keep the look Excel gives them.</remarks>
        /// <param name="chart">Chart to restyle.</param>
        /// <param name="preset">The dashboard appearance preset.</param>
        /// <param name="styleId">Optional chart style override.</param>
        /// <param name="colorStyleId">Optional chart color-style override.</param>
        /// <returns>The same chart for further editing.</returns>
        public static ExcelChart ApplyDashboardPreset(this ExcelChart chart, ExcelDashboardChartPreset preset = ExcelDashboardChartPreset.Comparison,
            int? styleId = null, int? colorStyleId = null) {
            ArgumentNullException.ThrowIfNull(chart);
            if (!Enum.IsDefined(typeof(ExcelDashboardChartPreset), preset))
                throw new ArgumentOutOfRangeException(nameof(preset));
            // Excel 2016 charts take their look from Excel's own chart style.
            if (!chart.IsExcel2016Chart) ApplyDashboardAppearance(chart, preset, styleId, colorStyleId);
            return chart;
        }

        /// <summary>Builds a dashboard table and optional chart from a data table.</summary>
        /// <param name="sheet">Worksheet that receives the dashboard.</param>
        /// <param name="data">Tabular data to write.</param>
        /// <param name="options">Dashboard layout and styling options.</param>
        /// <returns>Dashboard table range and generated chart metadata.</returns>
        public static ExcelDashboardResult AddDashboard(this ExcelSheet sheet, DataTable data, ExcelDashboardOptions? options = null) {
            ArgumentNullException.ThrowIfNull(sheet);
            return sheet.AddDashboardCore(data, options);
        }

        /// <summary>Creates a grouped subtotal summary block from a contiguous worksheet data range.</summary>
        /// <param name="sheet">Worksheet that holds the data.</param>
        /// <param name="options">Subtotal generation options.</param>
        /// <returns>Information about the generated summary block.</returns>
        public static ExcelSubtotalResult AddSubtotalSummary(this ExcelSheet sheet, ExcelSubtotalOptions options) {
            ArgumentNullException.ThrowIfNull(sheet);
            return sheet.AddSubtotalSummaryCore(options);
        }

        /// <summary>
        /// Adds a dashboard-ready chart from a range or table and applies preset styling.
        /// </summary>
        /// <param name="sheet">Worksheet that receives the chart.</param>
        /// <param name="options">Dashboard chart options.</param>
        /// <returns>The created chart.</returns>
        public static ExcelChart AddDashboardChart(this ExcelSheet sheet, ExcelDashboardChartOptions options) {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(options);
            if (!Enum.IsDefined(typeof(ExcelDashboardChartPreset), options.Preset)) throw new ArgumentOutOfRangeException(nameof(options.Preset));
            if (options.Row <= 0 || options.Row > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(options.Row), "Chart row must be between 1 and the Excel row limit.");
            if (options.Column <= 0 || options.Column > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(options.Column), "Chart column must be between 1 and the Excel column limit.");
            if (options.Width <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(options.Width), "Chart width must be greater than zero.");
            if (options.Height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(options.Height), "Chart height must be greater than zero.");
            bool useTable = !string.IsNullOrWhiteSpace(options.TableName);
            bool hasRange = !string.IsNullOrWhiteSpace(options.Range);
            if (hasRange == useTable) {
                throw new ArgumentException("Provide either Range or TableName.", nameof(options));
            }

            var preset = ResolveDashboardChartPreset(options.Preset);
            var chartType = options.ChartType ?? preset.ChartType;
            var chartOptions = new OfficeIMO.Excel.ExcelChartOptions {
                Row = options.Row,
                Column = options.Column,
                Width = options.Width ?? OfficeLength.Pixels(preset.WidthPixels),
                Height = options.Height ?? OfficeLength.Pixels(preset.HeightPixels),
                HasHeaders = useTable || options.HasHeaders,
                Title = options.Title,
                IncludeCachedData = options.IncludeCachedData,
                ChartSheetName = options.ChartSheetName,
                AltText = options.AltText,
                AltTextTitle = options.AltTextTitle,
                Decorative = options.Decorative,
                IncludeDataSummary = options.IncludeDataSummary
            };

            ExcelChart chart = sheet.AddChart(chartType, useTable ? options.TableName! : options.Range!, chartOptions);
            ApplyDashboardAppearance(chart, options.Preset, options.StyleId, options.ColorStyleId);
            return chart;
        }

        private static void ApplyDashboardAppearance(ExcelChart chart, ExcelDashboardChartPreset kind,
            int? styleId, int? colorStyleId) {
            var preset = ResolveDashboardChartPreset(kind);
            chart.ApplyStylePreset(new ExcelChartStylePreset(styleId ?? preset.StyleId, colorStyleId ?? preset.ColorStyleId));
            if (preset.HideLegend) {
                chart.HideLegend();
            } else {
                chart.Legend(preset.LegendPosition);
            }

            if (preset.ShowDataLabels) {
                chart.SetDataLabels(ExcelChart.ExplicitLabels(
                    showValue: preset.ShowDataLabelValues,
                    showCategoryName: preset.ShowDataLabelCategories,
                    showPercent: preset.ShowDataLabelPercent,
                    position: preset.DataLabelPosition));
            }

            switch (kind) {
                case ExcelDashboardChartPreset.KpiScorecard:
                    ApplyKpiScorecardDefaults(chart);
                    break;
                case ExcelDashboardChartPreset.Contribution:
                    ApplyContributionChartDefaults(chart);
                    break;
                case ExcelDashboardChartPreset.VarianceBridge:
                    ApplyVarianceWaterfallDefaults(chart);
                    break;
            }

            if (!string.IsNullOrWhiteSpace(chart.Title)) {
                chart.SetTitleTextStyle(fontSize: OfficeLength.Points(12), bold: true);
            }
        }

        private static void ApplyKpiScorecardDefaults(ExcelChart chart) {
            chart.HideLegend()
                .SetTitleTextStyle(fontSize: OfficeLength.Points(12), bold: true, color: OfficeColor.Parse("1F2937"))
                .SetValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("E5E7EB"), lineWidth: OfficeLength.Points(0.5))
                .SetValueAxisNumberFormat("#,##0", sourceLinked: false);
            OfficeChartDataLabelTemplate labels = ExcelChart.ExplicitLabels(position: OfficeChartDataLabelPosition.OutsideEnd, numberFormat: "#,##0");
            labels.FontSize = OfficeLength.Points(10);
            labels.Bold = true;
            labels.TextColor = OfficeColor.Parse("1F2937");
            chart.SetSeriesDataLabels(0, labels);
        }

        private static void ApplyContributionChartDefaults(ExcelChart chart) {
            OfficeChartDataLabelTemplate labels = ExcelChart.ExplicitLabels(showValue: false, showCategoryName: true, showPercent: true,
                position: OfficeChartDataLabelPosition.BestFit, numberFormat: "0%");
            labels.Separator = "\n";
            labels.FontSize = OfficeLength.Points(9);
            labels.TextColor = OfficeColor.Parse("374151");
            chart.SetSeriesDataLabels(0, labels);
        }

        private static void ApplyVarianceWaterfallDefaults(ExcelChart chart) {
            chart.SetValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("E5E7EB"), lineWidth: OfficeLength.Points(0.5))
                .SetValueAxisNumberFormat("#,##0", sourceLinked: false);
            OfficeChartDataLabelTemplate labels = ExcelChart.ExplicitLabels(position: OfficeChartDataLabelPosition.OutsideEnd, numberFormat: "#,##0");
            labels.FontSize = OfficeLength.Points(9);
            labels.TextColor = OfficeColor.Parse("374151");
            chart.SetSeriesDataLabels(0, labels);
        }

        private static ResolvedDashboardChartPreset ResolveDashboardChartPreset(ExcelDashboardChartPreset preset) {
            switch (preset) {
                case ExcelDashboardChartPreset.Trend:
                    return new ResolvedDashboardChartPreset(
                        OfficeChartType.Line,
                        widthPixels: 720,
                        heightPixels: 320,
                        styleId: 252,
                        colorStyleId: 11,
                        OfficeChartLegendPosition.Bottom,
                        hideLegend: false,
                        showDataLabels: false,
                        showDataLabelValues: false,
                        showDataLabelCategories: false,
                        showDataLabelPercent: false,
                        dataLabelPosition: null);
                case ExcelDashboardChartPreset.Contribution:
                    return new ResolvedDashboardChartPreset(
                        OfficeChartType.Pie,
                        widthPixels: 520,
                        heightPixels: 360,
                        styleId: 253,
                        colorStyleId: 12,
                        OfficeChartLegendPosition.Right,
                        hideLegend: false,
                        showDataLabels: true,
                        showDataLabelValues: false,
                        showDataLabelCategories: true,
                        showDataLabelPercent: true,
                        dataLabelPosition: OfficeChartDataLabelPosition.BestFit);
                case ExcelDashboardChartPreset.CompactComparison:
                    return new ResolvedDashboardChartPreset(
                        OfficeChartType.BarClustered,
                        widthPixels: 420,
                        heightPixels: 260,
                        styleId: 251,
                        colorStyleId: 10,
                        OfficeChartLegendPosition.Bottom,
                        hideLegend: true,
                        showDataLabels: true,
                        showDataLabelValues: true,
                        showDataLabelCategories: false,
                        showDataLabelPercent: false,
                        dataLabelPosition: OfficeChartDataLabelPosition.OutsideEnd);
                case ExcelDashboardChartPreset.StatusBreakdown:
                    return DefaultLook(OfficeChartType.Doughnut, 520, 320);
                case ExcelDashboardChartPreset.TopItems:
                    return DefaultLook(OfficeChartType.BarClustered, 640, 360);
                case ExcelDashboardChartPreset.KpiScorecard:
                    return DefaultLook(OfficeChartType.ColumnClustered, 520, 300);
                case ExcelDashboardChartPreset.VarianceBridge:
                    return DefaultLook(OfficeChartType.ColumnStacked, 720, 360);
                default:
                    return new ResolvedDashboardChartPreset(
                        OfficeChartType.ColumnClustered,
                        widthPixels: 640,
                        heightPixels: 360,
                        styleId: 251,
                        colorStyleId: 10,
                        OfficeChartLegendPosition.Bottom,
                        hideLegend: false,
                        showDataLabels: false,
                        showDataLabelValues: false,
                        showDataLabelCategories: false,
                        showDataLabelPercent: false,
                        dataLabelPosition: null);
            }
        }

        private static ResolvedDashboardChartPreset DefaultLook(OfficeChartType chartType, int widthPixels, int heightPixels) =>
            new ResolvedDashboardChartPreset(chartType, widthPixels, heightPixels, styleId: 251, colorStyleId: 10,
                OfficeChartLegendPosition.Bottom, hideLegend: false, showDataLabels: false, showDataLabelValues: false,
                showDataLabelCategories: false, showDataLabelPercent: false, dataLabelPosition: null);

        private sealed class ResolvedDashboardChartPreset {
            internal ResolvedDashboardChartPreset(
                OfficeChartType chartType,
                int widthPixels,
                int heightPixels,
                int styleId,
                int colorStyleId,
                OfficeChartLegendPosition legendPosition,
                bool hideLegend,
                bool showDataLabels,
                bool showDataLabelValues,
                bool showDataLabelCategories,
                bool showDataLabelPercent,
                OfficeChartDataLabelPosition? dataLabelPosition) {
                ChartType = chartType;
                WidthPixels = widthPixels;
                HeightPixels = heightPixels;
                StyleId = styleId;
                ColorStyleId = colorStyleId;
                LegendPosition = legendPosition;
                HideLegend = hideLegend;
                ShowDataLabels = showDataLabels;
                ShowDataLabelValues = showDataLabelValues;
                ShowDataLabelCategories = showDataLabelCategories;
                ShowDataLabelPercent = showDataLabelPercent;
                DataLabelPosition = dataLabelPosition;
            }

            internal OfficeChartType ChartType { get; }
            internal int WidthPixels { get; }
            internal int HeightPixels { get; }
            internal int StyleId { get; }
            internal int ColorStyleId { get; }
            internal OfficeChartLegendPosition LegendPosition { get; }
            internal bool HideLegend { get; }
            internal bool ShowDataLabels { get; }
            internal bool ShowDataLabelValues { get; }
            internal bool ShowDataLabelCategories { get; }
            internal bool ShowDataLabelPercent { get; }
            internal OfficeChartDataLabelPosition? DataLabelPosition { get; }
        }
    }
}
