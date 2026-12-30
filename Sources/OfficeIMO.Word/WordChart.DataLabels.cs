#pragma warning disable RS0026, RS0027 // The series is chosen by plot-order index or by name; only the name overloads take ignoreCase.
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

public partial class WordChart {
    /// <summary>
    /// Applies data label settings to every chart group. Template members left null keep the current setting.
    /// </summary>
    /// <param name="template">The label content, position, number format, separator, text, shape and leader-line settings.</param>
    /// <returns>The chart.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal WordChart SetDataLabels(OfficeChartDataLabelTemplate template) {
        OfficeOpenXmlChartDataLabels.Validate(template, singlePoint: false);
        OfficeXmlNode plot = PlotAreaOf(RequireClassicChart());
        foreach (OfficeXmlNode group in ChartGroups(plot).ToList()) {
            OfficeOpenXmlChartDataLabels.ApplyToGroup(group, labels => OfficeOpenXmlChartDataLabels.Apply(labels, template, LabelTheme));
        }
        SaveChartSpace();
        return this;
    }

    /// <summary>
    /// Applies data label settings to one series. Template members left null keep the current setting.
    /// </summary>
    /// <param name="seriesIndex">Zero-based series position in plot order.</param>
    /// <param name="template">The label settings.</param>
    /// <returns>The chart.</returns>
    public WordChart SetSeriesDataLabels(int seriesIndex, OfficeChartDataLabelTemplate template) {
        OfficeOpenXmlChartDataLabels.Validate(template, singlePoint: false);
        OfficeOpenXmlChartDataLabels.Apply(OfficeOpenXmlChartDataLabels.EnsureLabels(SeriesAt(seriesIndex)), template, LabelTheme);
        SaveChartSpace();
        return this;
    }

    /// <summary>
    /// Applies data label settings to the series with this name. Template members left null keep the current setting.
    /// </summary>
    /// <param name="seriesName">The series name.</param>
    /// <param name="template">The label settings.</param>
    /// <param name="ignoreCase">Whether the name is matched without regard to case.</param>
    /// <returns>The chart.</returns>
    public WordChart SetSeriesDataLabels(string seriesName, OfficeChartDataLabelTemplate template, bool ignoreCase = true) {
        OfficeOpenXmlChartDataLabels.Validate(template, singlePoint: false);
        OfficeOpenXmlChartDataLabels.Apply(OfficeOpenXmlChartDataLabels.EnsureLabels(SeriesNamed(seriesName, ignoreCase)), template, LabelTheme);
        SaveChartSpace();
        return this;
    }

    /// <summary>
    /// Applies data label settings to one point of a series. Leader lines belong to the whole series, so a template for
    /// one point cannot set them.
    /// </summary>
    /// <param name="seriesIndex">Zero-based series position in plot order.</param>
    /// <param name="pointIndex">Zero-based point index in the series.</param>
    /// <param name="template">The label settings.</param>
    /// <returns>The chart.</returns>
    public WordChart SetSeriesDataLabels(int seriesIndex, int pointIndex, OfficeChartDataLabelTemplate template) {
        ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
        OfficeOpenXmlChartDataLabels.Validate(template, singlePoint: true);
        OfficeOpenXmlChartDataLabels.Apply(OfficeOpenXmlChartDataLabels.EnsureLabel(SeriesAt(seriesIndex), pointIndex), template, LabelTheme);
        SaveChartSpace();
        return this;
    }

    /// <summary>
    /// Applies data label settings to one point of the series with this name. Leader lines belong to the whole series,
    /// so a template for one point cannot set them.
    /// </summary>
    /// <param name="seriesName">The series name.</param>
    /// <param name="pointIndex">Zero-based point index in the series.</param>
    /// <param name="template">The label settings.</param>
    /// <param name="ignoreCase">Whether the name is matched without regard to case.</param>
    /// <returns>The chart.</returns>
    public WordChart SetSeriesDataLabels(string seriesName, int pointIndex, OfficeChartDataLabelTemplate template, bool ignoreCase = true) {
        ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
        OfficeOpenXmlChartDataLabels.Validate(template, singlePoint: true);
        OfficeOpenXmlChartDataLabels.Apply(OfficeOpenXmlChartDataLabels.EnsureLabel(SeriesNamed(seriesName, ignoreCase), pointIndex), template, LabelTheme);
        SaveChartSpace();
        return this;
    }

    private OfficeTheme LabelTheme => _document?.EffectiveCreationTheme ?? OfficeTheme.Default;

    /// <summary>The first plotted series with this name.</summary>
    private OfficeXmlNode SeriesNamed(string seriesName, bool ignoreCase) {
        if (seriesName is null) throw new ArgumentNullException(nameof(seriesName));
        StringComparison comparison = ignoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        foreach (OfficeXmlNode series in PlottedSeries(PlotAreaOf(RequireClassicChart()))) {
            if (string.Equals(OfficeOpenXmlChartPlotSemantics.ReadSeriesName(series), seriesName, comparison)) return series;
        }
        throw new InvalidOperationException($"Series '{seriesName}' was not found.");
    }
}
