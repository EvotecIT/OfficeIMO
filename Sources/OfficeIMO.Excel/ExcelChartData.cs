using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

/// <summary>Chart values as the Excel reader and writer hold them, with colours already resolved against the workbook theme.</summary>
/// <remarks>The public contract is <see cref="OfficeChartData"/>; <see cref="ToShared"/> and <see cref="ExcelSheet"/> convert between the two.</remarks>
internal sealed class ExcelChartData {
    internal ExcelChartData(IEnumerable<string> categories, IEnumerable<ExcelChartSeries> series) {
        Categories = (categories ?? Array.Empty<string>()).ToList();
        Series = (series ?? Array.Empty<ExcelChartSeries>()).ToList();
        if (Series.Count == 0) throw new ArgumentException("At least one series is required.", nameof(series));
        foreach (ExcelChartSeries item in Series) {
            if (item.Values.Count != Categories.Count && item.XValues == null)
                throw new ArgumentException("Each series must match the categories count.", nameof(series));
            // The lists of a bubble series are cut to the shortest one once its hidden cells are left out.
            if (item.XValues != null && item.BubbleSizes == null && item.XValues.Count != item.Values.Count)
                throw new ArgumentException("Each series X values collection must match the series values count.", nameof(series));
        }
    }

    internal IReadOnlyList<string> Categories { get; }

    internal IReadOnlyList<ExcelChartSeries> Series { get; }

    /// <summary>Converts to the shared contract. A series carries its own chart type only when it differs from the chart's.</summary>
    internal OfficeChartData ToShared(OfficeChartType chartType) {
        IEnumerable<string> categories = Categories;
        if (Categories.Count == 0) {
            // A chart read from X and Y ranges has no labels; the shared contract names such points by their X values.
            IReadOnlyList<double>? xValues = Series.FirstOrDefault(series => series.XValues?.Count > 0)?.XValues;
            categories = xValues?.Select(value => OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture)) ?? new[] { string.Empty };
        }
        return new OfficeChartData(categories, Series.Select(series => series.ToShared(chartType)));
    }
}
