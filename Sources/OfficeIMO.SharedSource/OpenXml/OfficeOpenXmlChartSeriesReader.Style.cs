using static OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartTextReader;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeOpenXmlChartSeriesReader {
        /// <summary>
        /// Reads the native chart appearance. In best-effort projections a chart whose surfaces or text
        /// cannot be read keeps <paramref name="textStyle"/> (or the default style) and reports why.
        /// </summary>
        internal static OfficeChartStyle ReadStyleOrApproximate(IOfficeChartPart chartPart, OfficeXmlNode chart,
            OfficeChartType kind, OfficeXmlNode scheme, OfficeChartStyle? textStyle = null, int radialPointCount = 0,
            bool presentation = false, IReadOnlyCollection<uint>? drawnSeries = null) {
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            try {
                return ReadStyle(chartPart, chart, kind, scheme, textStyle, radialPointCount, presentation, drawnSeries);
            } catch (NotSupportedException exception) when (OfficeOpenXmlChartFidelityScope.AllowsApproximation) {
                OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
                OfficeOpenXmlChartFidelityScope.Record("The chart surfaces and text are drawn with default formatting: " + exception.Message);
                return OfficeOpenXmlChartAutomaticFrame.Read(chart.Parent, scheme, OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart), presentation)
                    .Apply(textStyle);
            }
        }

        internal static OfficeChartStyle ReadStyle(IOfficeChartPart chartPart, OfficeXmlNode chart, OfficeChartType kind, OfficeXmlNode scheme, OfficeChartStyle? textStyle = null,
            int radialPointCount = 0, bool presentation = false, IReadOnlyCollection<uint>? drawnSeries = null) {
            OfficeXmlNode colorMap = OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart);
            OfficeOpenXmlChartAutomaticFrame automatic = OfficeOpenXmlChartAutomaticFrame.Read(chart.Parent, scheme, colorMap, presentation);
            if (chart.Parent.Child(NsC, "roundedCorners").BoolVal() == true)
                OfficeOpenXmlChartFidelityScope.Approximate("Rounded native chart frames cannot be projected.",
                    "The rounded chart frame is drawn with square corners.");
            if (chart.Child(NsC, "legend").Children(NsC, "legendEntry").ToList().Any(entry => !entry.Child(NsC, "txPr").IsNone))
                OfficeOpenXmlChartFidelityScope.Approximate("Per-entry legend text formatting cannot be projected.",
                    "Legend entries with their own text formatting use the legend's text formatting.");
            foreach (OfficeXmlNode title in chart.ContentDescendants(NsC, "title")) {
                OfficeXmlNode titleShape = title.Child(NsC, "spPr");
                if (titleShape.IsNone) continue;
                if (!titleShape.HasChildElements() && !titleShape.HasAttributes) continue;
                Surface titleSurface = ReadSurface(titleShape, scheme, colorMap);
                if (!titleSurface.NoFill || !titleSurface.NoOutline || titleSurface.Fill.HasValue || titleSurface.Stroke.HasValue)
                    OfficeOpenXmlChartFidelityScope.Approximate("The title shape appearance cannot be projected.",
                        "A title's fill or border is left out.");
            }
            var legendShape = chart.Child(NsC, "legend").Child(NsC, "spPr");
            var legendSurface = ReadSurface(legendShape, scheme, colorMap);
            if (legendSurface.Dash is OfficeStrokeDashStyle legendDash && legendDash != OfficeStrokeDashStyle.Solid)
                OfficeOpenXmlChartFidelityScope.Approximate("The legend border dash cannot be projected.",
                    "The dashed legend border is drawn solid.");
            bool allowMultiline = kind == OfficeChartType.Bubble;
            bool allowMultilineTitles = allowMultiline || presentation && kind == OfficeChartType.Scatter;
            var titleText = ReadTitleText(chart, chart.Child(NsC, "title"), scheme, allowMultilineTitles);
            var defaultText = ReadNativeText(chart, chart, scheme, allowMultiline);
            var labelText = ReadLabels(chart, scheme, drawnSeries);
            var legendText = ReadNativeText(chart, chart.Child(NsC, "legend"), scheme, allowMultilineTitles);
            var axisText = ReadUniformNativeText(chart, TextAxes(chart), scheme, allowMultiline);
            var axisTitleText = ReadUniformNativeText(chart, TextAxes(chart).Select(axis => axis.Child(NsC, "title")).Where(title => !title.IsNone), scheme, allowMultilineTitles);
            var area = ReadSurface(chart.Parent.Child(NsC, "spPr"), scheme, colorMap);
            var plot = chart.Child(NsC, "plotArea");
            var plotStyle = ReadSurface(plot.Child(NsC, "spPr"), scheme, colorMap);
            OfficeXmlNode categoryAxis = OfficeXmlNode.None, valueAxis = OfficeXmlNode.None;
            if (!plot.IsNone && kind != OfficeChartType.Pie && kind != OfficeChartType.Doughnut) {
                var groups = OfficeOpenXmlChartAxisGroups.Create(plot);
                var layer = plot.Children().ToList().FirstOrDefault(element =>
                    element.LocalName.EndsWith("Chart", StringComparison.Ordinal) && groups.Read(element) == OfficeChartAxisGroup.Primary);
                var axes = layer.IsNone ? null : layer.Children(NsC, "axId").ToList().Select(reference => groups.Resolve(reference.UIntVal())).ToArray();
                bool numeric = kind == OfficeChartType.Scatter || kind == OfficeChartType.Bubble;
                categoryAxis = (numeric ? axes?.FirstOrDefault() : axes?.FirstOrDefault(axis => axis.IsChart("catAx") || axis.IsChart("dateAx"))) ?? OfficeXmlNode.None;
                valueAxis = (numeric ? axes?.Skip(1).FirstOrDefault() : axes?.FirstOrDefault(axis => axis.IsChart("valAx"))) ?? OfficeXmlNode.None;
            }
            var category = ReadSurface(categoryAxis.Child(NsC, "spPr"), scheme, colorMap);
            var value = ReadSurface(valueAxis.Child(NsC, "spPr"), scheme, colorMap);
            var categoryMajor = categoryAxis.Child(NsC, "majorGridlines");
            var valueMajor = valueAxis.Child(NsC, "majorGridlines");
            var categoryMinor = categoryAxis.Child(NsC, "minorGridlines");
            var valueMinor = valueAxis.Child(NsC, "minorGridlines");
            var categoryGrid = ReadSurface(categoryMajor.Child(NsC, "spPr"), scheme, colorMap);
            var valueGrid = ReadSurface(valueMajor.Child(NsC, "spPr"), scheme, colorMap);
            var categoryMinorGrid = ReadSurface(categoryMinor.Child(NsC, "spPr"), scheme, colorMap);
            var valueMinorGrid = ReadSurface(valueMinor.Child(NsC, "spPr"), scheme, colorMap);
            OfficeXmlNode radialSeries = kind is OfficeChartType.Pie or OfficeChartType.Doughnut
                ? plot.ContentDescendants(NsC, "ser").FirstOrDefault(series => IsPieSeriesGroup(series.Parent))
                : OfficeOpenXmlChartPlotSemantics.GetPointColoredSeries(plot);
            OfficeColor[]? radialPalette = radialSeries.IsNone ? null :
                OfficeOpenXmlThemeColorResolver.ReadRadialPalette(chartPart, radialSeries, radialPointCount, scheme);
            return new OfficeChartStyle() {
                SeriesPalette = radialPalette,
                FontFamily = textStyle?.FontFamily,
                BackgroundColor = OfficeChartValues.Or(area.Fill, automatic.Background),
                BorderColor = OfficeChartValues.Or(area.Stroke, automatic.Border),
                TextColor = OfficeChartValues.Or(defaultText.Color, automatic.Text),
                MutedTextColor = OfficeChartValues.Or(axisText.Color, automatic.Text),
                AxisTitleColor = axisTitleText.Color,
                TitleColor = titleText.Color ?? automatic.Text,
                TitleFontFamily = textStyle?.TitleFontFamily,
                TitleFontSize = OfficeChartValues.Points(titleText.Size) ?? OfficeChartStyle.Default.TitleFontSize,
                TitleFontStyle = titleText.Style,
                PlotAreaBackgroundColor = plotStyle.NoFill ? null : plotStyle.Fill ?? automatic.PlotBackground,
                PlotAreaBorderColor = plotStyle.NoOutline ? null : plotStyle.Stroke,
                ChartBorderWidth = OfficeChartValues.Points(area.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth),
                PlotAreaBorderWidth = OfficeChartValues.Points(plotStyle.Width),
                ChartBorderDashStyle = area.Dash,
                PlotAreaBorderDashStyle = plotStyle.Dash,
                LegendTextColor = legendText.Color,
                DataLabelTextColor = labelText.TextColor ?? defaultText.Color ?? automatic.Text,
                CategoryAxisColor = category.NoOutline ? OfficeColor.Transparent : category.Stroke ?? automatic.Line,
                ValueAxisColor = value.NoOutline ? OfficeColor.Transparent : value.Stroke ?? automatic.Line,
                CategoryAxisLineWidth = OfficeChartValues.Points(category.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth),
                ValueAxisLineWidth = OfficeChartValues.Points(value.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth),
                CategoryAxisLineDashStyle = category.Dash,
                ValueAxisLineDashStyle = value.Dash,
                CategoryGridlineColor = categoryGrid.Stroke ?? automatic.Line,
                ValueGridlineColor = valueGrid.Stroke ?? automatic.Line,
                CategoryGridlineWidth = OfficeChartValues.Points(categoryGrid.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth),
                ValueGridlineWidth = OfficeChartValues.Points(valueGrid.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth),
                CategoryGridlineDashStyle = categoryGrid.Dash,
                ValueGridlineDashStyle = valueGrid.Dash,
                ShowCategoryGridlines = !categoryMajor.IsNone && !categoryGrid.NoOutline,
                ShowValueGridlines = !valueMajor.IsNone && !valueGrid.NoOutline,
                CategoryMinorGridlineColor = categoryMinorGrid.Stroke ?? automatic.MinorGridline,
                ValueMinorGridlineColor = valueMinorGrid.Stroke ?? automatic.MinorGridline,
                CategoryMinorGridlineWidth = OfficeChartValues.Points(categoryMinorGrid.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth),
                ValueMinorGridlineWidth = OfficeChartValues.Points(valueMinorGrid.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth),
                CategoryMinorGridlineDashStyle = categoryMinorGrid.Dash,
                ValueMinorGridlineDashStyle = valueMinorGrid.Dash,
                ShowCategoryMinorGridlines = !categoryMinor.IsNone && !categoryMinorGrid.NoOutline,
                ShowValueMinorGridlines = !valueMinor.IsNone && !valueMinorGrid.NoOutline,
                ShowBorder = !area.NoOutline && (automatic.ShowBorder || area.Stroke.HasValue),
                LegendBackgroundColor = legendSurface.NoFill ? null : legendSurface.Fill,
                LegendBorderColor = legendSurface.NoOutline ? null : legendSurface.Stroke,
                LegendBorderWidth = OfficeChartValues.Points(legendSurface.Width),
                ShowBackground = !area.NoFill && (automatic.ShowBackground || area.Fill.HasValue)
            };
        }

        // The chart groups whose c:ser follows the pie series schema.
        private static bool IsPieSeriesGroup(OfficeXmlNode group) =>
            group.NamespaceId == NsC && group.LocalName is "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart";

        private readonly struct Surface {
            internal Surface(OfficeColor? fill, OfficeColor? stroke, double? width, OfficeStrokeDashStyle? dash, bool noFill, bool noOutline) {
                Fill = fill; Stroke = stroke; Width = width; Dash = dash; NoFill = noFill; NoOutline = noOutline;
            }
            internal OfficeColor? Fill { get; }
            internal OfficeColor? Stroke { get; }
            internal double? Width { get; }
            internal OfficeStrokeDashStyle? Dash { get; }
            internal bool NoFill { get; }
            internal bool NoOutline { get; }
        }

        private static Surface ReadSurface(OfficeXmlNode properties, OfficeXmlNode scheme, OfficeXmlNode colorMap) {
            if (properties.IsNone) return default;
            // An empty effect list, as Office writes on most chart surfaces, draws nothing.
            if (properties.Children().ToList().Any(child => !child.IsDrawing("solidFill") && !child.IsDrawing("noFill") && !child.IsDrawing("ln") &&
                !(child.IsDrawing("effectLst") && !child.HasChildElements())))
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface has an unsupported fill or effect.",
                    "A chart surface fill or effect the renderer cannot draw is left out.");
            var outline = properties.Child(NsA, "ln");
            // Office writes cap="flat" cmpd="sng" algn="ctr" and a round join on every chart surface.
            // Those defaults draw exactly; caps and joins only touch frame corners and axis-line ends,
            // which stay within a fraction of the hairline width at chart scale.
            if (outline.Attribute("cmpd") is string compound && compound != "sng")
                OfficeOpenXmlChartFidelityScope.Approximate("The chart outline attributes cannot be projected.",
                    "A compound chart outline is drawn as a single line.");
            if (outline.Attribute("algn") is string alignment && alignment != "ctr")
                OfficeOpenXmlChartFidelityScope.Approximate("The chart outline attributes cannot be projected.",
                    "An inset chart outline is drawn centred on its edge.");
            if (outline.Children().ToList().Any(child => !child.IsDrawing("solidFill") && !child.IsDrawing("noFill") && !child.IsDrawing("prstDash") &&
                    !child.IsDrawing("round") && !child.IsDrawing("bevel") && !(child.IsDrawing("miter") && !child.HasChildElements())))
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface has an unsupported outline.",
                    "A chart outline fill or line end the renderer cannot draw is drawn as a plain line.");
            if (OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(properties.Child(NsA, "solidFill")) ||
                OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(outline.Child(NsA, "solidFill")))
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface has an unsupported colour transform.",
                    "A chart surface colour transform the renderer cannot apply is ignored.");
            OfficeColor? fill = OfficeOpenXmlThemeColorResolver.ResolveColor(properties.Child(NsA, "solidFill"), scheme, colorMap: colorMap);
            OfficeColor? stroke = OfficeOpenXmlThemeColorResolver.ResolveColor(outline.Child(NsA, "solidFill"), scheme, colorMap: colorMap);
            if (!properties.Child(NsA, "solidFill").IsNone && !fill.HasValue || !outline.Child(NsA, "solidFill").IsNone && !stroke.HasValue)
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface colour cannot be resolved.",
                    "A chart surface colour that cannot be resolved is drawn with the default chart colour.");
            if (!outline.IsNone && outline.Child(NsA, "noFill").IsNone && !stroke.HasValue)
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface outline colour cannot be projected.",
                    "A chart surface outline colour that cannot be resolved is drawn with the default chart colour.");
            double? width = outline.IntAttr("w") is int emus ? emus / 12700d : null;
            if (width.HasValue && (width < 0 || width > OfficeChartStyleBounds.MaximumLineWidthPoints))
                throw new NotSupportedException("The chart outline width is outside the supported range.");
            if (width == 0) {
                width = outline.Child(NsA, "noFill").IsNone
                    ? OfficeChartStyleBounds.HairlineWidthPoints
                    : null;
            }
            var dash = ReadDash(outline);
            if (!outline.Child(NsA, "prstDash").IsNone && !dash.HasValue)
                throw new NotSupportedException("The chart outline dash pattern cannot be projected.");
            return new Surface(fill, stroke, width, dash, !properties.Child(NsA, "noFill").IsNone, !outline.Child(NsA, "noFill").IsNone);
        }
    }
}
