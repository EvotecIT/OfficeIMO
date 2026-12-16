using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Creates an editable native chart and embedded worksheet from the shared OfficeIMO chart contract.</summary>
    /// <param name="chartKind">
    /// Default chart family, with optional per-series kinds for supported combinations. Stock charts take three series
    /// (high, low, close) or four (open, high, low, close). Funnel, waterfall, box and whisker, treemap, sunburst,
    /// histogram and Pareto charts are written as Office 2016 charts, which earlier versions of Word don't show.
    /// </param>
    /// <param name="data">Categories, series, and their supported appearance.</param>
    /// <param name="options">Optional title, physical size and Word frame options. The default size is 600 by 600 pixels.</param>
    /// <returns>The created chart.</returns>
    [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // The typed AddChart overloads take other data arguments, so no call is ambiguous.
    public WordChart AddChart(OfficeChartType chartKind, OfficeChartData data, OfficeChartOptions? options = null) {
#pragma warning restore RS0026, RS0027
        OfficeLength? width = options?.Width;
        OfficeLength? height = options?.Height;
        if ((width ?? OfficeLength.Pixels(600)).ToEmus() <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Chart width must be positive.");
        if ((height ?? OfficeLength.Pixels(600)).ToEmus() <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Chart height must be positive.");
        WordChart chart;
        if (OfficeOpenXmlChartExWriter.IsChartExKind(chartKind)) {
            chart = WordChart.CreateChartEx(this, () => AddParagraph(), chartKind, data, options?.Title,
                width ?? OfficeLength.Pixels(600), height ?? OfficeLength.Pixels(600), (options as WordChartOptions)?.RoundedCorners ?? false);
        } else {
            byte[] workbook = OfficeOpenXmlChartWriter.BuildWorkbook(data, chartKind);
            chart = AddEmptyChart(options?.Title ?? "", (options as WordChartOptions)?.RoundedCorners ?? false, width, height)
                .ConfigureSharedData(chartKind, data, workbook);
        }
        chart.ApplyAccessibility(options, chartKind, data);
        return chart;
    }
}
