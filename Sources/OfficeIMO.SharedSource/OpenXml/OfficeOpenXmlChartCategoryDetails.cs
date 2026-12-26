using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads date axes, nested categories and data tables of charts.</summary>
internal static class OfficeOpenXmlChartCategoryDetails {
    // The largest budget of the chart readers, which refuse longer caches on their own.
    private const int MaximumDates = 1_000_000;

    internal static OfficeChartPlotDetails WithCategories(OfficeChartPlotDetails details, OfficeXmlNode plot, OfficeXmlNode scheme) {
        OfficeXmlNode axis = PrimaryCategoryAxis(plot);
        OfficeXmlNode categories = FirstCategories(plot);
        if (axis.IsChart("dateAx") && HasNumericCategories(categories)) {
            if (HasUnsupportedDateAxes(plot))
                OfficeOpenXmlChartFidelityScope.Record("All points are placed on the primary category axis, although the secondary one places them differently.");
            details = details with { DateAxis = ReadDateAxis(axis) };
        }
        return details with { Date1904 = Uses1904Dates(plot), CategoryLevels = ReadLevels(axis, categories), DataTable = ReadTable(plot.Child(NsC, "dTable"), scheme) };
    }

    // The first chart group with categories owns the primary axes, whatever their order in the file.
    private static OfficeXmlNode PrimaryCategoryAxis(OfficeXmlNode plot) {
        List<OfficeXmlNode> axes = CategoryAxes(plot);
        foreach (OfficeXmlNode group in plot.Children().ToList().Where(item => item.LocalName.EndsWith("Chart", StringComparison.Ordinal)))
            foreach (OfficeXmlNode reference in group.Children(NsC, "axId").ToList()) {
                OfficeXmlNode axis = axes.FirstOrDefault(item => item.Child(NsC, "axId").UIntVal() is uint id && id == reference.UIntVal());
                if (axis.Exists) return axis;
            }
        return axes.FirstOrDefault();
    }

    private static List<OfficeXmlNode> CategoryAxes(OfficeXmlNode plot) =>
        plot.Children().ToList().Where(item => item.IsChart("dateAx") || item.IsChart("catAx")).ToList();

    /// <summary>Whether the category axes place the same points differently. All points are drawn on the primary one.</summary>
    internal static bool HasUnsupportedDateAxes(OfficeXmlNode plot) {
        List<OfficeXmlNode> axes = CategoryAxes(plot);
        OfficeXmlNode categories = FirstCategories(plot);
        if (axes.Count < 2 || !axes.Any(axis => axis.IsChart("dateAx")) || !HasNumericCategories(categories)) return false;
        if (axes.All(axis => axis.IsChart("dateAx")))
            return axes.Select(axis => (axis.ChildVal(NsC, "baseTimeUnit"), axis.Child(NsC, "scaling").Child(NsC, "min").DoubleVal(),
                axis.Child(NsC, "scaling").Child(NsC, "max").DoubleVal())).Distinct().Skip(1).Any();
        // A date axis beside an ordinary one agrees with it only when its dates follow each other without gaps.
        IReadOnlyList<string> dates = OfficeOpenXmlChartCacheReader.ReadCachedStrings(categories, MaximumDates);
        return axes.Where(axis => axis.IsChart("dateAx")).Any(axis => OfficeChartDrawingRenderer.DateSlots.Create(ReadDateAxis(axis), dates, Uses1904Dates(plot)) is { } slots &&
            (slots.Count != dates.Count || slots.Slots.Where((slot, index) => slot != index).Any()));
    }

    private static bool Uses1904Dates(OfficeXmlNode plot) =>
        plot.Parent.Parent.Child(NsC, "date1904") is { IsNone: false } setting && setting.BoolVal() != false;

    private static OfficeChartDateAxis ReadDateAxis(OfficeXmlNode axis) => new(ReadUnit(axis, "baseTimeUnit"), axis.Child(NsC, "majorUnit").DoubleVal(),
        ReadUnit(axis, "majorTimeUnit"), ReadNumberFormat(axis)) {
        MinorUnit = axis.Child(NsC, "minorUnit").DoubleVal(),
        MinorTimeUnit = ReadUnit(axis, "minorTimeUnit"),
        Minimum = axis.Child(NsC, "scaling").Child(NsC, "min").DoubleVal(),
        Maximum = axis.Child(NsC, "scaling").Child(NsC, "max").DoubleVal()
    };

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
        OfficeXmlNode properties = table.Child(NsC, "spPr");
        if (OfficeOpenXmlChartPlotDetails.HasUnsupportedLineFormatting(properties, scheme))
            OfficeOpenXmlChartFidelityScope.Record("The data table is drawn without the fill, line or effect that cannot be reproduced.");
        OfficeChartPointStyle? line = OfficeOpenXmlChartPointStyles.ReadStyle(properties, scheme);
        OfficeOpenXmlChartTextReader.NativeText text = default;
        try {
            text = OfficeOpenXmlChartTextReader.ReadTableText(table, scheme);
        } catch (NotSupportedException) when (OfficeOpenXmlChartFidelityScope.AllowsApproximation) {
            OfficeOpenXmlChartFidelityScope.Record("The data table is drawn without the text formatting that cannot be reproduced.");
        }
        // Office takes the font from the paragraph and ignores a list style.
        OfficeXmlNode run = table.Child(NsC, "txPr").Child(NsA, "p").Child(NsA, "pPr").Child(NsA, "defRPr");
        OfficeFontStyle style = (run.BoolAttr("b") == true ? OfficeFontStyle.Bold : OfficeFontStyle.Regular) |
            (run.BoolAttr("i") == true ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
        string? family = run.Child(NsA, "latin").Attribute("typeface");
        return new OfficeChartDataTable(IsOn("showKeys"), IsOn("showHorzBorder"), IsOn("showVertBorder"), IsOn("showOutline"),
            line?.ShowOutline == false ? null : line?.OutlineColor ??
                OfficeOpenXmlChartAutomaticColors.ChartTint(OfficeOpenXmlChartPlotDetails.ReadDarkColor(scheme), 0.75D),
            line?.OutlineWidth?.ToPoints() ?? 1D) {
            TextColor = text.Color ?? OfficeOpenXmlThemeColorResolver.ResolveColor(run.Child(NsA, "solidFill"), scheme),
            FontSize = run.IntAttr("sz") is int size && size >= 100 && size <= 400000 ? size / 100D : null,
            FontFamily = text.Family ?? (family == null || family.StartsWith("+", StringComparison.Ordinal) ? null : family),
            FontStyle = text.Style ?? (run.Attribute("b") == null && run.Attribute("i") == null ? null : style)
        };

        bool IsOn(string name) => table.Child(NsC, name) is { IsNone: false } option && option.BoolVal() != false;
    }
}
