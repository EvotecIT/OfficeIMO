using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>
/// Writes theme defaults into newly authored charts; imported charts keep their formatting. Colors refer to the theme of
/// the document, so a chart follows when another theme is applied. Excel charts have fixed colors, because an .xls file
/// can't hold the transparency of the lines.
/// </summary>
internal static class OfficeOpenXmlChartThemeWriter {
    internal static void Apply(OfficeXmlNode space, OfficeTheme theme, bool fixedColors = false) {
        OfficeXmlNode chart = space.Child(NsC, "chart");
        if (space.IsNone || chart.IsNone) return;
        OfficeThemeChartStyle style = theme.ChartStyle;
        AddTextDefaults(space, style.AxisFont.Family, style.AxisFontSize, OfficeColor.Text, theme, fixedColors);
        OfficeXmlNode title = chart.Child(NsC, "title");
        if (!title.IsNone) ApplyTitle(title, theme, fixedColors);
        OfficeXmlNode legend = chart.Child(NsC, "legend");
        if (!legend.IsNone) {
            if (style.ShowLegend) AddTextDefaults(legend, style.AxisFont.Family, style.AxisFontSize, OfficeColor.Text, theme, fixedColors);
            else legend.Remove();
        }
        OfficeXmlNode plot = chart.Child(NsC, "plotArea");
        if (plot.IsNone) return;
        foreach (OfficeXmlNode axis in plot.Children()) {
            if (!(axis.NamespaceId == NsC && axis.LocalName is "catAx" or "dateAx" or "valAx" or "serAx")) continue;
            OfficeXmlChildOrder axisOrder = OrderOf(axis);
            AddTextDefaults(axis, style.AxisFont.Family, style.AxisFontSize, style.AxisTextColor, theme, fixedColors);
            if (axis.Child(NsC, "spPr").IsNone &&
                axis.Child(NsC, "delete").BoolVal() != true) {
                OfficeXmlNode properties = axis.CreateElement(NsC, "spPr");
                OfficeXmlNode outline = properties.AppendNew(NsA, "ln");
                outline.SetAttribute("w", Text(6350));
                if (axis.Is(NsC, "valAx")) outline.AppendNew(NsA, "noFill");
                else AppendLineFill(outline, style.AxisLineColor, theme, fixedColors);
                SetOrdered(axis, properties, axisOrder);
            }
            foreach (OfficeXmlNode grid in axis.Children(NsC, "majorGridlines")) {
                grid.RemoveChildren(NsC, "spPr");
                OfficeXmlNode properties = grid.CreateElement(NsC, "spPr");
                OfficeXmlNode outline = properties.AppendNew(NsA, "ln");
                outline.SetAttribute("w", Text(ToEmus(style.GridlineWidth)));
                AppendLineFill(outline, style.GridlineColor, theme, fixedColors);
                SetOrdered(grid, properties, CChartLinesView.Order);
            }
        }
        foreach (OfficeXmlNode bars in plot.Children(NsC, "barChart")) {
            OfficeXmlNode gap = bars.Child(NsC, "gapWidth");
            if (gap.IsNone) gap = SetOrdered(bars, bars.CreateElement(NsC, "gapWidth"), CBarChartView.Order);
            gap.SetAttribute("val", checked((ushort)style.BarGapPercent).ToString(CultureInfo.InvariantCulture));
        }
        // c:ser of a line, 3-D line or stock chart, which share the line series schema.
        foreach (OfficeXmlNode series in plot.DescendantsWhere(element => element.Is(NsC, "ser") &&
                     (element.Parent.Is(NsC, "lineChart") || element.Parent.Is(NsC, "line3DChart") || element.Parent.Is(NsC, "stockChart")))) {
            OfficeXmlNode properties = series.Child(NsC, "spPr");
            bool newProperties = properties.IsNone;
            if (newProperties) properties = series.CreateElement(NsC, "spPr");
            OfficeXmlNode outline = properties.Child(NsA, "ln");
            bool newOutline = outline.IsNone;
            if (newOutline) outline = properties.CreateElement(NsA, "ln");
            if (outline.Attribute("w") == null) outline.SetAttribute("w", Text(ToEmus(style.LineWidth)));
            if (newOutline) SetOrdered(properties, outline, DmlShapePropertiesView.Order);
            if (newProperties) SetOrdered(series, properties, CLineSerView.Order);
        }
        foreach (OfficeXmlNode labels in plot.ContentDescendants(NsC, "dLbls")) {
            if (labels.Child(NsC, "showVal").IsNone) {
                // c:delete and the formatting children are the two branches of one choice; adding c:showVal leaves the
                // formatting branch in place.
                labels.RemoveChildren(NsC, "delete");
                SetOrdered(labels, labels.CreateVal(NsC, "showVal", Text(style.ShowDataLabels)), CDLblsView.Order);
            }
            AddTextDefaults(labels, style.AxisFont.Family, style.AxisFontSize, OfficeColor.Text, theme, fixedColors);
        }
    }

    internal static void ApplyTitle(OfficeXmlNode title, OfficeTheme theme, bool fixedColors = false) {
        OfficeXmlNode rich = title.Child(NsC, "tx").Child(NsC, "rich");
        if (rich.IsNone) {
            AddTextDefaults(title, theme.ChartStyle.TitleFont.Family, theme.ChartStyle.TitleFontSize, OfficeColor.Text, theme, fixedColors);
            return;
        }
        // Office reads c:txPr only for a title without its own text. A typed title takes its defaults from its paragraphs.
        foreach (OfficeXmlNode paragraph in rich.Children(NsA, "p").ToList()) {
            OfficeXmlNode run = TitleRunDefaults(paragraph);
            if (run.Attribute("sz") == null && run.FirstChild.IsNone)
                AddRunDefaults(run, theme.ChartStyle.TitleFont.Family, theme.ChartStyle.TitleFontSize, OfficeColor.Text, theme, fixedColors);
        }
    }

    /// <summary>Has a typed axis title follow the text of the chart. Without defaults of its own Office draws it black in Arial.</summary>
    internal static void ApplyAxisTitle(OfficeXmlNode title) {
        foreach (OfficeXmlNode paragraph in title.Child(NsC, "tx").Child(NsC, "rich").Children(NsA, "p").ToList()) TitleRunDefaults(paragraph);
    }

    /// <summary>Replaces the text of a title and keeps the format of the old text's paragraph.</summary>
    internal static void ReplaceTitleText(OfficeXmlNode title, OfficeXmlNode text) {
        OfficeXmlNode old = title.Child(NsC, "tx").Child(NsC, "rich");
        if (old.IsNone) old = title.Child(NsC, "txPr");
        OfficeXmlNode format = old.Child(NsA, "p").Child(NsA, "pPr");
        if (format.Exists) {
            foreach (OfficeXmlNode paragraph in text.Child(NsC, "rich").Children(NsA, "p").ToList()) {
                paragraph.RemoveChildren(NsA, "pPr");
                paragraph.InsertBefore(format.Clone(), paragraph.FirstChild);
            }
        }
        title.RemoveChildren(NsC, "tx");
        SetOrdered(title, text, CTitleView.Order);
    }

    private static OfficeXmlNode TitleRunDefaults(OfficeXmlNode paragraph) =>
        paragraph.GetOrPrependChild(NsA, "pPr").GetOrPrependChild(NsA, "defRPr");

    internal static void RestoreAxisTextDefaults(OfficeXmlNode properties, OfficeTheme theme) {
        properties.SetAttribute("sz", Text(checked((int)Math.Round(theme.ChartStyle.AxisFontSize.ToPoints() * 100D))));
        properties.RemoveChildren(NsA, "solidFill");
        properties.RemoveChildren(NsA, "latin");
        SetOrdered(properties, OfficeOpenXmlChartDataLabels.SolidFill(properties, theme.ChartStyle.AxisTextColor, theme), DmlTextCharacterPropertiesView.Order);
        OfficeXmlNode latin = properties.CreateElement(NsA, "latin");
        latin.SetAttribute("typeface", theme.ChartStyle.AxisFont.Family);
        SetOrdered(properties, latin, DmlTextCharacterPropertiesView.Order);
    }

    private static void AddTextDefaults(OfficeXmlNode owner, string family, OfficeLength size, OfficeColor color, OfficeTheme theme, bool fixedColors) {
        if (!owner.Child(NsC, "txPr").IsNone) return;
        OfficeXmlNode text = owner.CreateElement(NsC, "txPr");
        text.AppendNew(NsA, "bodyPr");
        text.AppendNew(NsA, "lstStyle");
        OfficeXmlNode paragraph = text.AppendNew(NsA, "p");
        OfficeXmlNode paragraphProperties = paragraph.AppendNew(NsA, "pPr");
        OfficeXmlNode run = paragraphProperties.AppendNew(NsA, "defRPr");
        AddRunDefaults(run, family, size, color, theme, fixedColors);
        paragraph.AppendNew(NsA, "endParaRPr");
        SetOrdered(owner, text, OrderOf(owner));
    }

    private static void AddRunDefaults(OfficeXmlNode run, string family, OfficeLength size, OfficeColor color, OfficeTheme theme, bool fixedColors) {
        run.SetAttribute("sz", Text(checked((int)Math.Round(size.ToPoints() * 100D))));
        run.Append(OfficeOpenXmlChartDataLabels.SolidFill(run, fixedColors ? color.Resolve(theme) : color, theme));
        run.AppendNew(NsA, "latin").SetAttribute("typeface", family);
    }

    // The schema order of the elements that take text defaults.
    private static OfficeXmlChildOrder OrderOf(OfficeXmlNode owner) => owner.LocalName switch {
        "chartSpace" => CChartSpaceView.Order,
        "title" => CTitleView.Order,
        "legend" => CLegendView.Order,
        "catAx" => CCatAxView.Order,
        "dateAx" => CDateAxView.Order,
        "valAx" => CValAxView.Order,
        "serAx" => CSerAxView.Order,
        "dLbls" => CDLblsView.Order,
        _ => throw new InvalidOperationException("The element '" + owner.LocalName + "' takes no chart text defaults.")
    };

    /// <summary>
    /// Colors a line. Themes store the pale gray of their lines as a fixed color between the background and the text. It is
    /// written as the text color with the transparency that gives this gray, which stays pale on a light and a dark theme.
    /// </summary>
    private static void AppendLineFill(OfficeXmlNode outline, OfficeColor color, OfficeTheme theme, bool fixedColors) {
        OfficeXmlNode fill = OfficeOpenXmlChartDataLabels.SolidFill(outline, fixedColors ? color.Resolve(theme) : color, theme);
        if (!fixedColors && !color.IsThemeRole && color.A == byte.MaxValue && TextShare(color, theme.Palette) is double share) {
            fill.RemoveChildren(NsA, "srgbClr");
            OfficeXmlNode text = fill.AppendVal(NsA, "schemeClr", "tx1");
            if (share < 1D) text.AppendVal(NsA, "alpha", Text(checked((int)Math.Round(share * 100D) * 1000)));
        }
        outline.Append(fill);
    }

    // How much text color over the background gives the color, or null for a color with a hue of its own.
    private static double? TextShare(OfficeColor color, OfficeThemePalette palette) {
        int[] steps = { palette.Text.R - palette.Background.R, palette.Text.G - palette.Background.G, palette.Text.B - palette.Background.B };
        int[] offsets = { color.R - palette.Background.R, color.G - palette.Background.G, color.B - palette.Background.B };
        int range = steps.Sum();
        if (range == 0) return null;
        double share = offsets.Sum() / (double)range;
        if (share is <= 0D or > 1D) return null;
        return steps.Zip(offsets, (step, offset) => Math.Abs(step * share - offset)).Max() <= 16D ? share : null;
    }

    private static int ToEmus(OfficeLength value) => checked((int)Math.Round(value.ToPoints() * 12700D));
}
