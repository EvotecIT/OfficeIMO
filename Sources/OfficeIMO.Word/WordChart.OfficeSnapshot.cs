using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordChart {
    /// <summary>Reads supported native charts into the shared Drawing contract.</summary>
    /// <remarks>Includes bubble charts and supported category combinations with secondary value axes.
    /// Three-dimensional bar, line, area and pie charts and surface charts keep their view.
    /// Unqualified families, appearances and cached data return false without modifying the document.</remarks>
    /// <param name="snapshot">The cached chart data and supported presentation metadata.</param>
    /// <returns>True when a complete supported chart projection can be produced.</returns>
    public bool TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot) =>
        TryGetOfficeSnapshot(null, null, out snapshot, out _, out _);

    /// <summary>Reads the chart at an optional logical extent (point units by default) and reports why an unsupported chart cannot be projected, or which approximation (such as a three-dimensional chart drawn flat) a supported one uses. A caller that needs only the data ignores the colors.</summary>
    internal bool TryGetOfficeSnapshot(double? width, double? height, out OfficeChartSnapshot snapshot,
        out string? failureReason, out string? projectionNotice, bool dataOnly = false) {
        snapshot = null!;
        failureReason = null;
        projectionNotice = null;
        // A caller that only reads the data does not need the exact formatting.
        using OfficeOpenXmlChartFidelityScope? scope = dataOnly ? OfficeOpenXmlChartFidelityScope.Enter(OfficeChartFidelity.BestEffort) : null;
        try {
            WordPartView? chartEx = ChartExPart;
            if (chartEx != null && !OfficeOpenXmlChartExReader.IsDrawnType(chartEx.Root)) {
                return Fail(dataOnly ? "The Office 2016 chart type '" + ReadChartExKind() + "' is not supported."
                    : "Image and PDF export cannot draw the Office 2016 chart type '" + ReadChartExKind() + "'. Its data and formatting are kept.", out failureReason);
            }
            WordOwnedChartPart? waterfall = chartEx != null ? WordOwnedChartPart.ForReading(_document, chartEx) : null;
            IOfficeChartPart? part = waterfall != null ? OfficeOpenXmlChartExReader.Restate(waterfall, chartEx!.Root) : SharedChartPart;
            OfficeXmlNode chart = chartEx != null ? part!.ChartSpace.Child(NsC, "chart") : ResolvedForReading(CurrentChart, part);
            if (part == null || chart.IsNone) return Fail("The chart part is missing or has no chart.", out failureReason);
            // A formula-linked title without a usable cache cannot be rendered
            // faithfully from the chart part alone.
            if (OfficeOpenXmlChartTextReader.HasUncachedFormulaTitle(chart)) return Fail("The chart title is a formula without a cached value.", out failureReason);
            // The shared Drawing palette has no Word color-slot remapping metadata.
            // Preserve the native chart and report unsupported projection rather than
            // resolving theme slots through the unmapped document theme.
            if (!dataOnly && DocumentRemapsThemeColors()) return Fail("The document remaps theme color slots.", out failureReason);
            double renderWidth = width ?? GetWidthPoints();
            double renderHeight = height ?? GetHeightPoints();
            // A single 3-D group that the shared reader rejects keeps the flat projection of its cached data.
            // A rejected 2-D projection must never fall back through a less strict legacy reader.
            OfficeXmlNode plotArea = chart.Child(NsC, "plotArea");
            List<OfficeXmlNode>? groups = null;
            if (!plotArea.IsNone) {
                groups = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode element in plotArea.Children()) {
                    if (!element.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
                    groups.Add(element);
                    if (groups.Count > 10000) break;
                }
            }
            if (groups?.Count > 10000) return Fail("The chart has too many chart groups.", out failureReason);
            OfficeXmlNode scheme = waterfall?.ThemeColorScheme ?? ThemeColorScheme;
            bool flatFallback = groups != null && groups.Count == 1 && groups[0].NamespaceId == NsC && groups[0].LocalName is "bar3DChart" or "line3DChart" or "area3DChart" or "pie3DChart";
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            if (flatFallback && groups != null) {
                if (TryReadShared(out snapshot, out _)) return true;
                OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
                if (!TryGetSnapshot(chart, out var legacy, keepMissingValues: dataOnly) || !OfficeOpenXmlChartSeriesReader.TryReadKind(groups[0], out var legacyKind)) return Fail("The three-dimensional chart has no flat projection.", out failureReason);
                snapshot = new OfficeChartSnapshot(legacyKind, new OfficeChartData(legacy.Data.Categories, legacy.Data.Series.Select(series => series.ToOfficeSeries()).ToArray())) {
                    Name = legacy.Name,
                    Title = legacy.Title ?? OfficeOpenXmlChartPlotSemantics.ReadAutomaticTitle(chart),
                    Width = global::OfficeIMO.OfficeLength.Points(width ?? legacy.WidthPoints),
                    Height = global::OfficeIMO.OfficeLength.Points(height ?? legacy.HeightPoints),
                    RadialLayout = legacy.RadialLayout
                };
                projectionNotice = "The three-dimensional " + groups[0].LocalName.Replace("3DChart", string.Empty) + " chart is drawn as a flat two-dimensional chart.";
                return true;
            }
            return TryReadShared(out snapshot, out failureReason);

            bool TryReadShared(out OfficeChartSnapshot result, out string? failure) {
                try {
                    return ReadShared(out result, out failure);
                } catch (Exception exception) when (flatFallback) {
                    result = null!;
                    failure = exception.Message;
                    return false;
                }
            }

            bool ReadShared(out OfficeChartSnapshot result, out string? failure) {
                result = null!;
                failure = null;
                var data = OfficeOpenXmlChartSeriesReader.ReadPlot(part, chart, scheme, (int)MaxCachedChartPoints,
                    out var kind, out var bubbleScale, out var bubbleMode);
                if (data == null) return Fail("The chart family, series appearance or cached data has no shared chart projection.", out failure);
                var textReader = new OfficeOpenXmlChartTextReader(part.HostFontScheme);
                OfficeChartStyle? textStyle = null;
                string? axisTitleFont = null;
                if (textReader.TryReadSharedTextStyle(chart, out var sharedText) &&
                    textReader.TryReadAxisTitleTypeface(chart, OfficeOpenXmlChartTextReader.ReadChartDefaultTypeface(chart), out var titleFont)) {
                    textStyle = sharedText;
                    axisTitleFont = titleFont;
                } else if (OfficeOpenXmlChartFidelityScope.AllowsApproximation) {
                    OfficeOpenXmlChartFidelityScope.Record("Chart text that mixes fonts is drawn in the default chart font.");
                } else {
                    return Fail("The chart text formatting cannot be projected.", out failure);
                }
                OfficeChartData officeData = data.ToData();
                result = new OfficeChartSnapshot(kind, officeData) {
                    Name = ReadDrawingName(),
                    Title = ReadTitle(chart) ?? OfficeOpenXmlChartPlotSemantics.ReadAutomaticTitle(chart),
                    Width = global::OfficeIMO.OfficeLength.Points(renderWidth),
                    Height = global::OfficeIMO.OfficeLength.Points(renderHeight),
                    Style = OfficeOpenXmlChartSeriesReader.ReadStyleOrApproximate(part, chart, kind, scheme, textStyle, data.Categories.Count, visibility: data.Visibility),
                    Layout = OfficeOpenXmlChartSeriesReader.ReadLayout(chart, kind, officeData, axisTitleFont, scheme, data),
                    BubbleScalePercent = bubbleScale,
                    BubbleSizeMode = bubbleMode,
                    RadialLayout = OfficeOpenXmlChartRadialLayout.Read(chart)
                };
                if (chartEx != null) result = OfficeOpenXmlChartExReader.AsStoredType(result, chartEx.Root);
                if (OfficeChartDrawingRenderer.HasUnsupportedAxisUnitBudget(result)) {
                    result = null!;
                    return Fail("The axis units produce more ticks than the shared chart renderer draws.", out failure);
                }
                return true;
            }
        } catch (Exception exception) {
            snapshot = null!;
            failureReason = exception is NotSupportedException or InvalidDataException
                ? exception.Message
                : exception.GetType().Name + ": " + exception.Message;
            return false;
        }

        static bool Fail(string reason, out string? failure) {
            failure = reason;
            return false;
        }
    }
}
