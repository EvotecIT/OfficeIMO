using System.Collections.ObjectModel;
using System.Diagnostics.CodeAnalysis;

using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Dependency-free chart categories and series used by shared OfficeIMO visual renderers.
/// </summary>
public sealed class OfficeChartData {
    /// <summary>
    /// Initializes a chart data snapshot.
    /// </summary>
    /// <param name="categories">Category labels, or numeric X values encoded as invariant strings for scatter charts.</param>
    /// <param name="series">Series values to render.</param>
    public OfficeChartData(IEnumerable<string> categories, IEnumerable<OfficeSeries> series) {
        ArgumentNullException.ThrowIfNull(categories);

        ArgumentNullException.ThrowIfNull(series);

        Categories = new ReadOnlyCollection<string>(new List<string>(categories));
        Series = new ReadOnlyCollection<OfficeSeries>(new List<OfficeSeries>(series));
        if (Categories.Count == 0) {
            throw new ArgumentException("Chart data requires at least one category.", nameof(categories));
        }

        if (Series.Count == 0) {
            throw new ArgumentException("Chart data requires at least one series.", nameof(series));
        }
    }

    /// <summary>Creates chart data from typed rows: one category label per row and series aligned with the rows.</summary>
    /// <param name="items">The rows to chart.</param>
    /// <param name="category">Selects the category of a row. Values are formatted with the invariant culture.</param>
    /// <param name="series">Series with one value per row, for example from <see cref="OfficeSeries.From{T, TValue}"/>.</param>
    public static OfficeChartData From<T, TCategory>(IEnumerable<T> items, Func<T, TCategory> category, params OfficeSeries[] series) =>
        OfficeTypedChartData.Create(items, category, series);

    /// <summary>Creates chart data from typed rows by property name; each series is named after its property.</summary>
    /// <param name="items">The rows to chart.</param>
    /// <param name="category">The property that holds the category.</param>
    /// <param name="series">The numeric properties to chart.</param>
    public static OfficeChartData From<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> items, string category, params string[] series) =>
        OfficeTypedChartData.Create(items, category, series);

    /// <summary>Category labels, or numeric X values encoded as invariant strings for scatter charts.</summary>
    public IReadOnlyList<string> Categories { get; }

    /// <summary>Series values aligned with chart categories.</summary>
    public IReadOnlyList<OfficeSeries> Series { get; }
}
