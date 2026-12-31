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
            bool presentation = false, SourceVisibility? visibility = null) {
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            try {
                return ReadStyle(chartPart, chart, kind, scheme, textStyle, radialPointCount, presentation, visibility);
            } catch (NotSupportedException exception) when (OfficeOpenXmlChartFidelityScope.AllowsApproximation) {
                OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
                OfficeOpenXmlChartFidelityScope.Record("The chart surfaces and text are drawn with default formatting: " + exception.Message);
                return OfficeOpenXmlChartAutomaticFrame.Read(chart.Parent, scheme, OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart), presentation)
                    .Apply(textStyle);
            }
        }

        internal static OfficeChartStyle ReadStyle(IOfficeChartPart chartPart, OfficeXmlNode chart, OfficeChartType kind, OfficeXmlNode scheme, OfficeChartStyle? textStyle = null,
            int radialPointCount = 0, bool presentation = false, SourceVisibility? visibility = null) {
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
            var labels = ReadLabels(chart, scheme, visibility);
            var legendText = ReadNativeText(chart, chart.Child(NsC, "legend"), scheme, allowMultilineTitles);
            var axisText = ReadUniformNativeText(chart, LabelAxes(chart), scheme, allowMultiline);
            var axisTitleText = ReadUniformNativeText(chart, TextAxes(chart).Select(axis => axis.Child(NsC, "title")).Where(title => !title.IsNone), scheme, allowMultilineTitles);
            var area = ReadSurface(chart.Parent.Child(NsC, "spPr"), scheme, colorMap, area: true);
            var plot = chart.Child(NsC, "plotArea");
            var plotStyle = ReadSurface(plot.Child(NsC, "spPr"), scheme, colorMap, area: true);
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
            // The line of a deleted axis is never drawn.
            var category = OfficeOpenXmlChartSecondaryAxis.IsDeleted(categoryAxis) ? default : ReadSurface(categoryAxis.Child(NsC, "spPr"), scheme, colorMap);
            var value = OfficeOpenXmlChartSecondaryAxis.IsDeleted(valueAxis) ? default : ReadSurface(valueAxis.Child(NsC, "spPr"), scheme, colorMap);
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
                BackgroundColor = OfficeChartValues.Or(area.Fill ?? area.Paint?.FillColor, automatic.Background),
                BackgroundFill = area.Paint,
                BorderColor = OfficeChartValues.Or(area.Stroke, automatic.Border),
                TextColor = OfficeChartValues.Or(defaultText.Color, automatic.Text),
                MutedTextColor = OfficeChartValues.Or(axisText.Color, automatic.Text),
                AxisTitleColor = axisTitleText.Color,
                TitleColor = titleText.Color ?? automatic.Text,
                TitleFontFamily = textStyle?.TitleFontFamily,
                TitleFontSize = OfficeChartValues.Points(titleText.Size) ?? OfficeChartStyle.Default.TitleFontSize,
                TitleFontStyle = titleText.Style,
                PlotAreaBackgroundColor = plotStyle.NoFill ? null : plotStyle.Fill ?? plotStyle.Paint?.FillColor ?? automatic.PlotBackground,
                PlotAreaFill = plotStyle.Paint,
                PlotAreaBorderColor = plotStyle.NoOutline ? null : plotStyle.Stroke,
                ChartBorderWidth = OfficeChartValues.Points(area.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth),
                PlotAreaBorderWidth = OfficeChartValues.Points(plotStyle.Width),
                ChartBorderDashStyle = area.Dash,
                PlotAreaBorderDashStyle = plotStyle.Dash,
                LegendTextColor = legendText.Color,
                DataLabelTextColor = labels.TextColor ?? defaultText.Color ?? automatic.Text,
                DataLabelFillColor = labels.Fill,
                DataLabelBorderColor = labels.Border,
                DataLabelBorderWidth = OfficeChartValues.Points(labels.BorderWidth),
                DataLabelBorderDashStyle = labels.BorderDash,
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
                ShowBackground = !area.NoFill && (automatic.ShowBackground || area.Fill.HasValue || area.Paint != null)
            };
        }

    }
}
