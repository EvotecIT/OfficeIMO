using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads date axes, nested categories and data tables of charts.</summary>
internal static class OfficeOpenXmlChartCategoryDetails {
    internal static OfficeChartPlotDetails WithCategories(OfficeChartPlotDetails details, OfficeXmlNode plot, OfficeXmlNode scheme) {
        OfficeXmlNode axis = plot.Children().ToList().FirstOrDefault(item => item.IsChart("dateAx") || item.IsChart("catAx"));
        OfficeXmlNode categories = FirstCategories(plot);
        if (axis.IsChart("dateAx") && HasNumericCategories(categories)) {
            if (HasUnsupportedDateAxis(axis))
                OfficeOpenXmlChartFidelityScope.Record("The limits of the date axis are ignored, and trendlines join its points as if they were evenly spaced.");
            details = details with {
                DateAxis = new OfficeChartDateAxis(ReadUnit(axis, "baseTimeUnit"), axis.Child(NsC, "majorUnit").DoubleVal(),
                    ReadUnit(axis, "majorTimeUnit"), ReadNumberFormat(axis))
            };
        }
        return details with { CategoryLevels = ReadLevels(axis, categories), DataTable = ReadTable(plot.Child(NsC, "dTable"), scheme) };
    }

    /// <summary>Whether a date axis has limits, or uneven dates with trendlines, which are not drawn by date.</summary>
    internal static bool HasUnsupportedDateAxis(OfficeXmlNode axis) {
        OfficeXmlNode scaling = axis.Child(NsC, "scaling");
        return scaling.Child(NsC, "min").Exists || scaling.Child(NsC, "max").Exists ||
            axis.Parent.ContentDescendants(NsC, "trendline").Count > 0 && !OfficeOpenXmlChartPlotDetails.HasEvenDates(axis);
    }

    /// <summary>Reads the display format of numeric categories, resolving a source-linked format from the category cache.</summary>
    internal static string? ReadNumberFormat(OfficeXmlNode axis) {
        if (!axis.IsChart("catAx") && !axis.IsChart("dateAx")) return null;
        OfficeXmlNode numbering = axis.Child(NsC, "numFmt");
        string? format = numbering.Attribute("formatCode");
        if (numbering.BoolAttr("sourceLinked") == true || string.IsNullOrWhiteSpace(format)) {
            OfficeXmlNode parent = axis.Parent;
            if (parent.IsChart("plotArea"))
                format = parent.ContentDescendants(NsC, "cat")
                    .Select(categories => categories.Child(NsC, "numRef").Child(NsC, "numCache").ChildText(NsC, "formatCode"))
                    .FirstOrDefault(code => !string.IsNullOrWhiteSpace(code)) ?? format;
        }
        return string.IsNullOrWhiteSpace(format) || string.Equals(format, "General", StringComparison.OrdinalIgnoreCase)
            ? null : format;
    }

    private static OfficeXmlNode FirstCategories(OfficeXmlNode plot) => plot.Children().ToList()
        .Where(group => group.LocalName.EndsWith("Chart", StringComparison.Ordinal))
        .SelectMany(group => group.Children(NsC, "ser").ToList()).Select(series => series.Child(NsC, "cat")).FirstOrDefault(item => item.Exists);

    private static bool HasNumericCategories(OfficeXmlNode categories) =>
        categories.Child(NsC, "numRef").Child(NsC, "numCache").Exists || categories.Child(NsC, "numLit").Exists;

    private static OfficeChartDateUnit? ReadUnit(OfficeXmlNode axis, string name) => axis.ChildVal(NsC, name) switch {
        "days" => OfficeChartDateUnit.Days,
        "months" => OfficeChartDateUnit.Months,
        "years" => OfficeChartDateUnit.Years,
        _ => null
    };

    private static OfficeChartCategoryLevels? ReadLevels(OfficeXmlNode axis, OfficeXmlNode categories) {
        List<OfficeXmlNode> levels = categories.Child(NsC, "multiLvlStrRef").Child(NsC, "multiLvlStrCache").Children(NsC, "lvl").ToList();
        if (levels.Count < 2) return null;
        var outer = levels.Skip(1).Select(level => (IReadOnlyList<OfficeChartCategoryGroup>)level.Children(NsC, "pt").ToList()
            .Select(point => new OfficeChartCategoryGroup((int)Math.Min(point.UIntAttr("idx") ?? 0U, int.MaxValue), point.ChildText(NsC, "v") ?? string.Empty))
            .OrderBy(group => group.Start).ToArray()).ToArray();
        return new OfficeChartCategoryLevels(outer, axis.Child(NsC, "noMultiLvlLbl") is { IsNone: false } plain && plain.BoolVal() != false);
    }

    private static OfficeChartDataTable? ReadTable(OfficeXmlNode table, OfficeXmlNode scheme) {
        if (table.IsNone) return null;
        OfficeXmlNode properties = table.Child(NsC, "spPr"), text = table.Child(NsC, "txPr");
        if (OfficeOpenXmlChartPlotDetails.HasUnsupportedLineFormatting(properties, scheme))
            OfficeOpenXmlChartFidelityScope.Record("The data table is drawn without the fill, line or effect that cannot be reproduced.");
        OfficeChartPointStyle? line = OfficeOpenXmlChartPointStyles.ReadStyle(properties, scheme);
        OfficeXmlNode run = text.Child(NsA, "p").Child(NsA, "pPr").Child(NsA, "defRPr");
        OfficeFontStyle style = (run.BoolAttr("b") == true ? OfficeFontStyle.Bold : OfficeFontStyle.Regular) |
            (run.BoolAttr("i") == true ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
        string? family = run.Child(NsA, "latin").Attribute("typeface");
        return new OfficeChartDataTable(IsOn("showKeys"), IsOn("showHorzBorder"), IsOn("showVertBorder"), IsOn("showOutline"),
            line?.ShowOutline == false ? null : line?.OutlineColor ??
                OfficeOpenXmlChartAutomaticColors.ChartTint(OfficeOpenXmlChartPlotDetails.ReadDarkColor(scheme), 0.75D),
            line?.OutlineWidth?.ToPoints() ?? 1D) {
            TextColor = OfficeOpenXmlThemeColorResolver.ResolveColor(run.Child(NsA, "solidFill"), scheme),
            FontSize = run.IntAttr("sz") is int size && size >= 100 && size <= 400000 ? size / 100D : null,
            FontFamily = family == null || family.StartsWith("+", StringComparison.Ordinal) ? null : family,
            FontStyle = run.Attribute("b") == null && run.Attribute("i") == null ? null : style
        };

        bool IsOn(string name) => table.Child(NsC, name) is { IsNone: false } option && option.BoolVal() != false;
    }
}
