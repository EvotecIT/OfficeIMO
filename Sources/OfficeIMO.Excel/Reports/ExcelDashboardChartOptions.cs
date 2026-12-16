namespace OfficeIMO.Excel.Reports {
    /// <summary>
    /// Common dashboard chart workflows.
    /// </summary>
    public enum ExcelDashboardChartPreset {
        /// <summary>Clustered column chart for comparing categories or variances.</summary>
        Comparison,
        /// <summary>Line chart for trends over time or ordered categories, such as revenue or volume.</summary>
        Trend,
        /// <summary>Pie chart with category and percent labels for contribution and mix analysis.</summary>
        Contribution,
        /// <summary>Compact clustered bar chart for dashboards with limited space.</summary>
        CompactComparison,
        /// <summary>Doughnut chart for status, category or allocation breakdowns.</summary>
        StatusBreakdown,
        /// <summary>Clustered bar chart for top-N rankings.</summary>
        TopItems,
        /// <summary>Compact column chart with bold value labels for KPI scorecards.</summary>
        KpiScorecard,
        /// <summary>Stacked column chart for variance bridges prepared with helper series.</summary>
        VarianceBridge
    }

    /// <summary>
    /// Options for adding a dashboard-ready chart from a worksheet range or table. Placement, title, size and
    /// accessibility come from <see cref="ExcelChartOptions"/>; a size left unset uses the preset's size.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelDashboardChartOptions : ExcelChartOptions {
        /// <summary>Dashboard chart preset.</summary>
        public ExcelDashboardChartPreset Preset { get; set; } = ExcelDashboardChartPreset.Comparison;

        /// <summary>A1 range containing chart data.</summary>
        public string? Range { get; set; }

        /// <summary>Table name containing chart data.</summary>
        public string? TableName { get; set; }

        /// <summary>Optional chart type override.</summary>
        public OfficeChartType? ChartType { get; set; }

        /// <summary>Optional chart style id override.</summary>
        public int? StyleId { get; set; }

        /// <summary>Optional chart color style id override.</summary>
        public int? ColorStyleId { get; set; }
    }
}
