using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Writes theme defaults into newly authored charts; imported charts keep their formatting.</summary>
internal static class OfficeOpenXmlChartThemeWriter {
    internal static void Apply(OfficeXmlNode space, OfficeTheme theme) {
        OfficeXmlNode chart = space.Child(NsC, "chart");
        if (space.IsNone || chart.IsNone) return;
        OfficeThemeChartStyle style = theme.ChartStyle;
        AddTextDefaults(space, style.AxisFont.Family, style.AxisFontSize, theme.Palette.Text);
        OfficeXmlNode title = chart.Child(NsC, "title");
        if (!title.IsNone) ApplyTitle(title, theme);
        OfficeXmlNode legend = chart.Child(NsC, "legend");
        if (!legend.IsNone) {
            if (style.ShowLegend) AddTextDefaults(legend, style.AxisFont.Family, style.AxisFontSize, theme.Palette.Text);
            else legend.Remove();
        }
        OfficeXmlNode plot = chart.Child(NsC, "plotArea");
        if (plot.IsNone) return;
        foreach (OfficeXmlNode axis in plot.Children()) {
            if (!(axis.NamespaceId == NsC && axis.LocalName is "catAx" or "dateAx" or "valAx" or "serAx")) continue;
            OfficeXmlChildOrder axisOrder = OrderOf(axis);
            AddTextDefaults(axis, style.AxisFont.Family, style.AxisFontSize, style.AxisTextColor.Resolve(theme));
            if (axis.Child(NsC, "spPr").IsNone &&
                axis.Child(NsC, "delete").BoolVal() != true) {
                OfficeXmlNode properties = axis.CreateElement(NsC, "spPr");
                OfficeXmlNode outline = properties.AppendNew(NsA, "ln");
                outline.SetAttribute("w", Text(6350));
                if (axis.Is(NsC, "valAx")) outline.AppendNew(NsA, "noFill");
                else AppendFill(outline, style.AxisLineColor.Resolve(theme));
                SetOrdered(axis, properties, axisOrder);
            }
            foreach (OfficeXmlNode grid in axis.Children(NsC, "majorGridlines")) {
                grid.RemoveChildren(NsC, "spPr");
                OfficeXmlNode properties = grid.CreateElement(NsC, "spPr");
                OfficeXmlNode outline = properties.AppendNew(NsA, "ln");
                outline.SetAttribute("w", Text(ToEmus(style.GridlineWidth)));
                AppendFill(outline, style.GridlineColor.Resolve(theme));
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
            AddTextDefaults(labels, style.AxisFont.Family, style.AxisFontSize, theme.Palette.Text);
        }
    }

    internal static void ApplyTitle(OfficeXmlNode title, OfficeTheme theme) {
        OfficeXmlNode rich = title.Child(NsC, "tx").Child(NsC, "rich");
        if (rich.IsNone) {
            AddTextDefaults(title, theme.ChartStyle.TitleFont.Family, theme.ChartStyle.TitleFontSize, theme.Palette.Text);
            return;
        }
        // Office reads c:txPr only for a title without its own text. A typed title takes its defaults from its paragraphs.
        foreach (OfficeXmlNode paragraph in rich.Children(NsA, "p").ToList()) {
            OfficeXmlNode run = TitleRunDefaults(paragraph);
            if (run.Attribute("sz") == null && run.FirstChild.IsNone)
                AddRunDefaults(run, theme.ChartStyle.TitleFont.Family, theme.ChartStyle.TitleFontSize, theme.Palette.Text);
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
        OfficeXmlNode fill = properties.CreateElement(NsA, "solidFill");
        fill.AppendVal(NsA, "srgbClr", theme.ChartStyle.AxisTextColor.Resolve(theme).ToRgbHex());
        SetOrdered(properties, fill, DmlTextCharacterPropertiesView.Order);
        OfficeXmlNode latin = properties.CreateElement(NsA, "latin");
        latin.SetAttribute("typeface", theme.ChartStyle.AxisFont.Family);
        SetOrdered(properties, latin, DmlTextCharacterPropertiesView.Order);
    }

    private static void AddTextDefaults(OfficeXmlNode owner, string family, OfficeLength size, OfficeColor color) {
        if (!owner.Child(NsC, "txPr").IsNone) return;
        OfficeXmlNode text = owner.CreateElement(NsC, "txPr");
        text.AppendNew(NsA, "bodyPr");
        text.AppendNew(NsA, "lstStyle");
        OfficeXmlNode paragraph = text.AppendNew(NsA, "p");
        OfficeXmlNode paragraphProperties = paragraph.AppendNew(NsA, "pPr");
        OfficeXmlNode run = paragraphProperties.AppendNew(NsA, "defRPr");
        AddRunDefaults(run, family, size, color);
        paragraph.AppendNew(NsA, "endParaRPr");
        SetOrdered(owner, text, OrderOf(owner));
    }

    private static void AddRunDefaults(OfficeXmlNode run, string family, OfficeLength size, OfficeColor color) {
        run.SetAttribute("sz", Text(checked((int)Math.Round(size.ToPoints() * 100D))));
        AppendFill(run, color);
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

    // Appends a:solidFill holding a:srgbClr.
    private static void AppendFill(OfficeXmlNode parent, OfficeColor color) =>
        parent.AppendNew(NsA, "solidFill").AppendVal(NsA, "srgbClr", color.ToRgbHex());

    private static int ToEmus(OfficeLength value) => checked((int)Math.Round(value.ToPoints() * 12700D));
}
