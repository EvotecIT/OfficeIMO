using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        ///     Adds a basic clustered column chart with default data.
        /// </summary>
        internal PowerPointChart AddChart() {
            return AddChartInternal(OfficeChartType.ColumnClustered, null, 0L, 0L, 5486400L, 3200400L);
        }

        /// <summary>
        ///     Adds a basic clustered column chart with default data at a specific position.
        /// </summary>
        internal PowerPointChart AddChart(long left, long top, long width, long height) {
            return AddChartInternal(OfficeChartType.ColumnClustered, null, left, top, width, height);
        }

        /// <summary>
        ///     Adds a basic clustered column chart with default data using centimeter measurements.
        /// </summary>
        internal PowerPointChart AddChartCm(double leftCm, double topCm, double widthCm, double heightCm) {
            return AddChart(
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a basic clustered column chart with default data using inch measurements.
        /// </summary>
        internal PowerPointChart AddChartInches(double leftInches, double topInches, double widthInches,
            double heightInches) {
            return AddChart(
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a basic clustered column chart with default data using point measurements.
        /// </summary>
        internal PowerPointChart AddChartPoints(double leftPoints, double topPoints, double widthPoints,
            double heightPoints) {
            return AddChart(
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a clustered column chart using the supplied data.
        /// </summary>
        internal PowerPointChart AddChart(PowerPointChartData data, long left = 0L, long top = 0L, long width = 5486400L,
            long height = 3200400L) {
            ArgumentNullException.ThrowIfNull(data);

            return AddChartInternal(OfficeChartType.ColumnClustered, data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a clustered column chart using the supplied data with centimeter measurements.
        /// </summary>
        internal PowerPointChart AddChartCm(PowerPointChartData data, double leftCm, double topCm, double widthCm,
            double heightCm) {
            return AddChart(data,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a clustered column chart using the supplied data with inch measurements.
        /// </summary>
        internal PowerPointChart AddChartInches(PowerPointChartData data, double leftInches, double topInches,
            double widthInches, double heightInches) {
            return AddChart(data,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a clustered column chart using the supplied data with point measurements.
        /// </summary>
        internal PowerPointChart AddChartPoints(PowerPointChartData data, double leftPoints, double topPoints,
            double widthPoints, double heightPoints) {
            return AddChart(data,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a clustered column chart using object data selectors.      
        /// </summary>
        internal PowerPointChart AddChart<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddChart(items, categorySelector, 0L, 0L, 5486400L, 3200400L, seriesDefinitions);
        }

        /// <summary>
        ///     Adds a clustered column chart using object data selectors (centimeters).
        /// </summary>
        internal PowerPointChart AddChartCm<T>(IEnumerable<T> items, Func<T, string> categorySelector, double leftCm,
            double topCm, double widthCm, double heightCm, params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddChart(items, categorySelector,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a clustered column chart using object data selectors (inches).
        /// </summary>
        internal PowerPointChart AddChartInches<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            double leftInches, double topInches, double widthInches, double heightInches,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddChart(items, categorySelector,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a clustered column chart using object data selectors (points).
        /// </summary>
        internal PowerPointChart AddChartPoints<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            double leftPoints, double topPoints, double widthPoints, double heightPoints,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddChart(items, categorySelector,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a clustered column chart using object data selectors at a specific position.
        /// </summary>
        internal PowerPointChart AddChart<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            long left, long top, long width, long height,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            var data = PowerPointChartData.From(items, categorySelector, seriesDefinitions);
            return AddChartInternal(OfficeChartType.ColumnClustered, data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a line chart with default data.
        /// </summary>
        internal PowerPointChart AddLineChart() {
            return AddChartInternal(OfficeChartType.Line, null, 0L, 0L, 5486400L, 3200400L);
        }

        /// <summary>
        ///     Adds a line chart with default data at a specific position.
        /// </summary>
        internal PowerPointChart AddLineChart(long left, long top, long width, long height) {
            return AddChartInternal(OfficeChartType.Line, null, left, top, width, height);
        }

        /// <summary>
        ///     Adds a line chart with default data using centimeter measurements.
        /// </summary>
        internal PowerPointChart AddLineChartCm(double leftCm, double topCm, double widthCm, double heightCm) {
            return AddLineChart(
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a line chart with default data using inch measurements.
        /// </summary>
        internal PowerPointChart AddLineChartInches(double leftInches, double topInches, double widthInches,
            double heightInches) {
            return AddLineChart(
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a line chart with default data using point measurements.
        /// </summary>
        internal PowerPointChart AddLineChartPoints(double leftPoints, double topPoints, double widthPoints,
            double heightPoints) {
            return AddLineChart(
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a line chart using the supplied data.
        /// </summary>
        internal PowerPointChart AddLineChart(PowerPointChartData data, long left = 0L, long top = 0L, long width = 5486400L,
            long height = 3200400L) {
            ArgumentNullException.ThrowIfNull(data);

            return AddChartInternal(OfficeChartType.Line, data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a line chart using the supplied data with centimeter measurements.
        /// </summary>
        internal PowerPointChart AddLineChartCm(PowerPointChartData data, double leftCm, double topCm, double widthCm,
            double heightCm) {
            return AddLineChart(data,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a line chart using the supplied data with inch measurements.
        /// </summary>
        internal PowerPointChart AddLineChartInches(PowerPointChartData data, double leftInches, double topInches,
            double widthInches, double heightInches) {
            return AddLineChart(data,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a line chart using the supplied data with point measurements.
        /// </summary>
        internal PowerPointChart AddLineChartPoints(PowerPointChartData data, double leftPoints, double topPoints,
            double widthPoints, double heightPoints) {
            return AddLineChart(data,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a line chart using object data selectors.
        /// </summary>
        internal PowerPointChart AddLineChart<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddLineChart(items, categorySelector, 0L, 0L, 5486400L, 3200400L, seriesDefinitions);
        }

        /// <summary>
        ///     Adds a line chart using object data selectors (centimeters).
        /// </summary>
        internal PowerPointChart AddLineChartCm<T>(IEnumerable<T> items, Func<T, string> categorySelector, double leftCm,
            double topCm, double widthCm, double heightCm, params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddLineChart(items, categorySelector,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a line chart using object data selectors (inches).
        /// </summary>
        internal PowerPointChart AddLineChartInches<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            double leftInches, double topInches, double widthInches, double heightInches,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddLineChart(items, categorySelector,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a line chart using object data selectors (points).
        /// </summary>
        internal PowerPointChart AddLineChartPoints<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            double leftPoints, double topPoints, double widthPoints, double heightPoints,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddLineChart(items, categorySelector,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a line chart using object data selectors at a specific position.
        /// </summary>
        internal PowerPointChart AddLineChart<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            long left, long top, long width, long height,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            var data = PowerPointChartData.From(items, categorySelector, seriesDefinitions);
            return AddChartInternal(OfficeChartType.Line, data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a scatter chart with default data.
        /// </summary>
        internal PowerPointChart AddScatterChart() {
            return AddScatterChartInternal(null, 0L, 0L, 5486400L, 3200400L);
        }

        /// <summary>
        ///     Adds a scatter chart with default data at a specific position.
        /// </summary>
        internal PowerPointChart AddScatterChart(long left, long top, long width, long height) {
            return AddScatterChartInternal(null, left, top, width, height);
        }

        /// <summary>
        ///     Adds a scatter chart with default data using centimeter measurements.
        /// </summary>
        internal PowerPointChart AddScatterChartCm(double leftCm, double topCm, double widthCm, double heightCm) {
            return AddScatterChart(
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a scatter chart with default data using inch measurements.
        /// </summary>
        internal PowerPointChart AddScatterChartInches(double leftInches, double topInches, double widthInches,
            double heightInches) {
            return AddScatterChart(
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a scatter chart with default data using point measurements.
        /// </summary>
        internal PowerPointChart AddScatterChartPoints(double leftPoints, double topPoints, double widthPoints,
            double heightPoints) {
            return AddScatterChart(
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a scatter chart using the supplied data.
        /// </summary>
        internal PowerPointChart AddScatterChart(PowerPointScatterChartData data, long left = 0L, long top = 0L,
            long width = 5486400L, long height = 3200400L) {
            ArgumentNullException.ThrowIfNull(data);

            return AddScatterChartInternal(data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a scatter chart using the supplied data with centimeter measurements.
        /// </summary>
        internal PowerPointChart AddScatterChartCm(PowerPointScatterChartData data, double leftCm, double topCm, double widthCm,
            double heightCm) {
            return AddScatterChart(data,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a scatter chart using the supplied data with inch measurements.
        /// </summary>
        internal PowerPointChart AddScatterChartInches(PowerPointScatterChartData data, double leftInches, double topInches,
            double widthInches, double heightInches) {
            return AddScatterChart(data,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a scatter chart using the supplied data with point measurements.
        /// </summary>
        internal PowerPointChart AddScatterChartPoints(PowerPointScatterChartData data, double leftPoints, double topPoints,
            double widthPoints, double heightPoints) {
            return AddScatterChart(data,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a scatter chart using object data selectors.
        /// </summary>
        internal PowerPointChart AddScatterChart<T>(IEnumerable<T> items, Func<T, double> xSelector,
            params PowerPointScatterChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddScatterChart(items, xSelector, 0L, 0L, 5486400L, 3200400L, seriesDefinitions);
        }

        /// <summary>
        ///     Adds a scatter chart using object data selectors (centimeters).
        /// </summary>
        internal PowerPointChart AddScatterChartCm<T>(IEnumerable<T> items, Func<T, double> xSelector, double leftCm,
            double topCm, double widthCm, double heightCm, params PowerPointScatterChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddScatterChart(items, xSelector,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a scatter chart using object data selectors (inches).
        /// </summary>
        internal PowerPointChart AddScatterChartInches<T>(IEnumerable<T> items, Func<T, double> xSelector,
            double leftInches, double topInches, double widthInches, double heightInches,
            params PowerPointScatterChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddScatterChart(items, xSelector,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a scatter chart using object data selectors (points).
        /// </summary>
        internal PowerPointChart AddScatterChartPoints<T>(IEnumerable<T> items, Func<T, double> xSelector,
            double leftPoints, double topPoints, double widthPoints, double heightPoints,
            params PowerPointScatterChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddScatterChart(items, xSelector,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a scatter chart using object data selectors at a specific position.
        /// </summary>
        internal PowerPointChart AddScatterChart<T>(IEnumerable<T> items, Func<T, double> xSelector,
            long left, long top, long width, long height,
            params PowerPointScatterChartSeriesDefinition<T>[] seriesDefinitions) {
            var data = PowerPointScatterChartData.From(items, xSelector, seriesDefinitions);
            return AddScatterChartInternal(data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a pie chart with default data.
        /// </summary>
        internal PowerPointChart AddPieChart() {
            return AddChartInternal(OfficeChartType.Pie, null, 0L, 0L, 5486400L, 3200400L);
        }

        /// <summary>
        ///     Adds a pie chart with default data at a specific position.
        /// </summary>
        internal PowerPointChart AddPieChart(long left, long top, long width, long height) {
            return AddChartInternal(OfficeChartType.Pie, null, left, top, width, height);
        }

        /// <summary>
        ///     Adds a pie chart with default data using centimeter measurements.
        /// </summary>
        internal PowerPointChart AddPieChartCm(double leftCm, double topCm, double widthCm, double heightCm) {
            return AddPieChart(
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a pie chart with default data using inch measurements.
        /// </summary>
        internal PowerPointChart AddPieChartInches(double leftInches, double topInches, double widthInches,
            double heightInches) {
            return AddPieChart(
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a pie chart with default data using point measurements.
        /// </summary>
        internal PowerPointChart AddPieChartPoints(double leftPoints, double topPoints, double widthPoints,
            double heightPoints) {
            return AddPieChart(
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a pie chart using the supplied data.
        /// </summary>
        internal PowerPointChart AddPieChart(PowerPointChartData data, long left = 0L, long top = 0L, long width = 5486400L,
            long height = 3200400L) {
            ArgumentNullException.ThrowIfNull(data);

            return AddChartInternal(OfficeChartType.Pie, data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a pie chart using the supplied data with centimeter measurements.
        /// </summary>
        internal PowerPointChart AddPieChartCm(PowerPointChartData data, double leftCm, double topCm, double widthCm,
            double heightCm) {
            return AddPieChart(data,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a pie chart using the supplied data with inch measurements.
        /// </summary>
        internal PowerPointChart AddPieChartInches(PowerPointChartData data, double leftInches, double topInches,
            double widthInches, double heightInches) {
            return AddPieChart(data,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a pie chart using the supplied data with point measurements.
        /// </summary>
        internal PowerPointChart AddPieChartPoints(PowerPointChartData data, double leftPoints, double topPoints,
            double widthPoints, double heightPoints) {
            return AddPieChart(data,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a pie chart using object data selectors.
        /// </summary>
        internal PowerPointChart AddPieChart<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddPieChart(items, categorySelector, 0L, 0L, 5486400L, 3200400L, seriesDefinitions);
        }

        /// <summary>
        ///     Adds a pie chart using object data selectors (centimeters).
        /// </summary>
        internal PowerPointChart AddPieChartCm<T>(IEnumerable<T> items, Func<T, string> categorySelector, double leftCm,
            double topCm, double widthCm, double heightCm, params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddPieChart(items, categorySelector,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a pie chart using object data selectors (inches).
        /// </summary>
        internal PowerPointChart AddPieChartInches<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            double leftInches, double topInches, double widthInches, double heightInches,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddPieChart(items, categorySelector,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a pie chart using object data selectors (points).
        /// </summary>
        internal PowerPointChart AddPieChartPoints<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            double leftPoints, double topPoints, double widthPoints, double heightPoints,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddPieChart(items, categorySelector,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a pie chart using object data selectors at a specific position.
        /// </summary>
        internal PowerPointChart AddPieChart<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            long left, long top, long width, long height,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            var data = PowerPointChartData.From(items, categorySelector, seriesDefinitions);
            return AddChartInternal(OfficeChartType.Pie, data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a doughnut chart with default data.
        /// </summary>
        internal PowerPointChart AddDoughnutChart() {
            return AddChartInternal(OfficeChartType.Doughnut, null, 0L, 0L, 5486400L, 3200400L);
        }

        /// <summary>
        ///     Adds a doughnut chart with default data at a specific position.
        /// </summary>
        internal PowerPointChart AddDoughnutChart(long left, long top, long width, long height) {
            return AddChartInternal(OfficeChartType.Doughnut, null, left, top, width, height);
        }

        /// <summary>
        ///     Adds a doughnut chart with default data using centimeter measurements.
        /// </summary>
        internal PowerPointChart AddDoughnutChartCm(double leftCm, double topCm, double widthCm, double heightCm) {
            return AddDoughnutChart(
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a doughnut chart with default data using inch measurements.
        /// </summary>
        internal PowerPointChart AddDoughnutChartInches(double leftInches, double topInches, double widthInches,
            double heightInches) {
            return AddDoughnutChart(
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a doughnut chart with default data using point measurements.
        /// </summary>
        internal PowerPointChart AddDoughnutChartPoints(double leftPoints, double topPoints, double widthPoints,
            double heightPoints) {
            return AddDoughnutChart(
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a doughnut chart using the supplied data.
        /// </summary>
        internal PowerPointChart AddDoughnutChart(PowerPointChartData data, long left = 0L, long top = 0L, long width = 5486400L,
            long height = 3200400L) {
            ArgumentNullException.ThrowIfNull(data);

            return AddChartInternal(OfficeChartType.Doughnut, data, left, top, width, height);
        }

        /// <summary>
        ///     Adds a doughnut chart using the supplied data with centimeter measurements.
        /// </summary>
        internal PowerPointChart AddDoughnutChartCm(PowerPointChartData data, double leftCm, double topCm, double widthCm,
            double heightCm) {
            return AddDoughnutChart(data,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm));
        }

        /// <summary>
        ///     Adds a doughnut chart using the supplied data with inch measurements.
        /// </summary>
        internal PowerPointChart AddDoughnutChartInches(PowerPointChartData data, double leftInches, double topInches,
            double widthInches, double heightInches) {
            return AddDoughnutChart(data,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches));
        }

        /// <summary>
        ///     Adds a doughnut chart using the supplied data with point measurements.
        /// </summary>
        internal PowerPointChart AddDoughnutChartPoints(PowerPointChartData data, double leftPoints, double topPoints,
            double widthPoints, double heightPoints) {
            return AddDoughnutChart(data,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints));
        }

        /// <summary>
        ///     Adds a doughnut chart using object data selectors.
        /// </summary>
        internal PowerPointChart AddDoughnutChart<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddDoughnutChart(items, categorySelector, 0L, 0L, 5486400L, 3200400L, seriesDefinitions);
        }

        /// <summary>
        ///     Adds a doughnut chart using object data selectors (centimeters).
        /// </summary>
        internal PowerPointChart AddDoughnutChartCm<T>(IEnumerable<T> items, Func<T, string> categorySelector, double leftCm,
            double topCm, double widthCm, double heightCm, params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddDoughnutChart(items, categorySelector,
                PowerPointUnits.FromCentimeters(leftCm),
                PowerPointUnits.FromCentimeters(topCm),
                PowerPointUnits.FromCentimeters(widthCm),
                PowerPointUnits.FromCentimeters(heightCm),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a doughnut chart using object data selectors (inches).
        /// </summary>
        internal PowerPointChart AddDoughnutChartInches<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            double leftInches, double topInches, double widthInches, double heightInches,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddDoughnutChart(items, categorySelector,
                PowerPointUnits.FromInches(leftInches),
                PowerPointUnits.FromInches(topInches),
                PowerPointUnits.FromInches(widthInches),
                PowerPointUnits.FromInches(heightInches),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a doughnut chart using object data selectors (points).
        /// </summary>
        internal PowerPointChart AddDoughnutChartPoints<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            double leftPoints, double topPoints, double widthPoints, double heightPoints,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            return AddDoughnutChart(items, categorySelector,
                PowerPointUnits.FromPoints(leftPoints),
                PowerPointUnits.FromPoints(topPoints),
                PowerPointUnits.FromPoints(widthPoints),
                PowerPointUnits.FromPoints(heightPoints),
                seriesDefinitions);
        }

        /// <summary>
        ///     Adds a doughnut chart using object data selectors at a specific position.
        /// </summary>
        internal PowerPointChart AddDoughnutChart<T>(IEnumerable<T> items, Func<T, string> categorySelector,
            long left, long top, long width, long height,
            params PowerPointChartSeriesDefinition<T>[] seriesDefinitions) {
            var data = PowerPointChartData.From(items, categorySelector, seriesDefinitions);
            return AddChartInternal(OfficeChartType.Doughnut, data, left, top, width, height);
        }

        private PowerPointChart AddChartInternal(OfficeChartType chartKind, PowerPointChartData? data, long left, long top, long width, long height) {
            PowerPointChartData chartData = data ?? PowerPointChartData.CreateDefault();
            OfficeChartData shared = PowerPointUtils.ToSharedChartData(chartData);
            byte[] workbookBytes = OfficeOpenXmlChartWriter.BuildWorkbook(shared, OfficeChartType.ColumnClustered);
            return AddChartInternal(workbookBytes,
                (chartPart, embeddedRelId) => PowerPointUtils.PopulateChart(chartPart, embeddedRelId, shared, chartKind),
                left, top, width, height);
        }

        private PowerPointChart AddScatterChartInternal(PowerPointScatterChartData? data, long left, long top, long width, long height) {
            PowerPointScatterChartData chartData = data ?? PowerPointScatterChartData.CreateDefault();
            OfficeChartData shared = PowerPointUtils.ToSharedChartData(chartData);
            byte[] workbookBytes = OfficeOpenXmlChartWriter.BuildWorkbook(shared, OfficeChartType.Scatter);
            return AddChartInternal(workbookBytes,
                (chartPart, embeddedRelId) => PowerPointUtils.PopulateChart(chartPart, embeddedRelId, shared, OfficeChartType.Scatter),
                left, top, width, height);
        }

        private PowerPointChart AddChartInternal(byte[] workbookBytes, Action<IOfficeChartPart, string> populateChart,
            long left, long top, long width, long height) {
            PowerPointChartAxisIdGenerator.EnsureSeeded(PartRef.Document);
            uint shapeId = AllocateShapeId();
            PowerPointPartRef owner = PartRef;
            string chartId = string.Empty;
            string workbookId = string.Empty;
            PowerPointChartPart? storage = OwnerDocument?.TryAddPackageChartStorage(owner, workbookBytes,
                out chartId, out workbookId);
            if (storage == null) {
                storage = AddSdkChartStorage(workbookBytes, out chartId, out workbookId);
                owner = PartRef;
            }

            OfficeXmlNode frame = default;
            try {
                populateChart(storage, workbookId);
                OfficeOpenXmlChartThemeWriter.Apply(storage.ChartSpace, AuthoringTheme);
                storage.MarkEdited();
                frame = CreateChartFrame(owner, shapeId, chartId, left, top, width, height);
                var chart = (PowerPointChart)WrapSlideShape(frame, owner)!;
                owner.MarkEdited();
                return TrackShape(chart);
            } catch {
                frame.Remove();
                owner.RemoveRelationshipIfUnused(chartId, owner, deleteDetachedGraph: true);
                throw;
            }
        }

        private OfficeXmlNode CreateChartFrame(PowerPointPartRef part, uint shapeId, string chartId,
            long left, long top, long width, long height) {
            const int p = OfficeXmlNamespaces.PresentationML;
            const int a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode tree = new PSlideView(part.Root).GetOrAddCSld().GetOrAddSpTree().Element;
            OfficeXmlNode frame = tree.CreateElement(p, "graphicFrame");
            OfficeXmlNode nonVisual = frame.AppendNew(p, "nvGraphicFramePr");
            OfficeXmlNode drawing = nonVisual.AppendNew(p, "cNvPr");
            drawing.SetUInt32Attribute("id", shapeId);
            drawing.SetAttribute("name", GenerateUniqueName("Chart"));
            nonVisual.AppendNew(p, "cNvGraphicFramePr");
            nonVisual.AppendNew(p, "nvPr");
            OfficeXmlNode transform = frame.AppendNew(p, "xfrm");
            OfficeXmlNode offset = transform.AppendNew(a, "off");
            offset.SetInt64Attribute("x", left);
            offset.SetInt64Attribute("y", top);
            OfficeXmlNode extents = transform.AppendNew(a, "ext");
            extents.SetInt64Attribute("cx", width);
            extents.SetInt64Attribute("cy", height);
            OfficeXmlNode graphic = frame.AppendNew(a, "graphic").AppendNew(a, "graphicData");
            graphic.SetAttribute("uri", OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.Chart)!);
            graphic.AppendNew(OfficeXmlNamespaces.Chart, "chart").SetAttribute(OfficeXmlNamespaces.Relationships, "id", chartId);
            return tree.InsertBefore(frame, FindTerminalPresentationExtension(tree));
        }

        private PowerPointChartPart AddSdkChartStorage(byte[] workbookBytes, out string chartRelId, out string embeddedRelId) {
            string chartPartUri = PowerPointPartFactory.GetIndexedPartUri(
                SlidePart.OpenXmlPackage,
                "ppt/charts",
                "chart",
                ".xml",
                allowBaseWithoutIndex: false);
            ChartPart chartPart = PowerPointPartFactory.CreatePart<ChartPart>(
                SlidePart,
                contentType: null,
                chartPartUri);
            chartRelId = SlidePart.GetIdOfPart(chartPart);

            // Embed workbook + styles/colors exactly like the template
            string stylePartUri = PowerPointPartFactory.GetIndexedPartUri(
                SlidePart.OpenXmlPackage,
                "ppt/charts",
                "style",
                ".xml",
                allowBaseWithoutIndex: false);
            ChartStylePart stylePart = PowerPointPartFactory.CreatePart<ChartStylePart>(
                chartPart,
                contentType: null,
                stylePartUri);
            using (var style = new MemoryStream(PowerPointUtils.DefaultChartStyle, writable: false)) stylePart.FeedData(style);
            string colorStylePartUri = PowerPointPartFactory.GetIndexedPartUri(
                SlidePart.OpenXmlPackage,
                "ppt/charts",
                "colors",
                ".xml",
                allowBaseWithoutIndex: false);
            ChartColorStylePart colorStylePart = PowerPointPartFactory.CreatePart<ChartColorStylePart>(
                chartPart,
                contentType: null,
                colorStylePartUri);
            using (var colors = new MemoryStream(PowerPointUtils.DefaultChartColorStyle, writable: false)) colorStylePart.FeedData(colors);

            string embeddedPartUri = PowerPointPartFactory.GetIndexedPartUri(
                SlidePart.OpenXmlPackage,
                "ppt/embeddings",
                "Microsoft_Excel_Worksheet",
                ".xlsx",
                allowBaseWithoutIndex: false);
            EmbeddedPackagePart embedded = PowerPointPartFactory.CreatePart<EmbeddedPackagePart>(
                chartPart,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                embeddedPartUri);
            using (var ms = new MemoryStream(workbookBytes)) {
                embedded.FeedData(ms);
            }

            embeddedRelId = chartPart.GetIdOfPart(embedded);
            chartPart.ChartSpace = new C.ChartSpace();
            return new PowerPointChartPart(PowerPointPartRef.FromSdk(chartPart), PartRef);
        }

    }
}
