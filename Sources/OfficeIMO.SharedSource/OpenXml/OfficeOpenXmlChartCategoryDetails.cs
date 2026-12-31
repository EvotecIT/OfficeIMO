using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads date axes, nested categories and data tables of charts.</summary>
internal static class OfficeOpenXmlChartCategoryDetails {
    // The largest budget of the chart readers, which refuse longer caches on their own.
    private const int MaximumDates = 1_000_000;

    internal static OfficeChartPlotDetails WithCategories(OfficeChartPlotDetails details, OfficeXmlNode plot, OfficeXmlNode scheme,
        OfficeOpenXmlChartSourceFormats.CellReader? cells = null) {
        OfficeXmlNode axis = PrimaryCategoryAxis(plot);
        OfficeXmlNode categories = FirstCategories(plot, cells);
        if (HasUnsupportedDateAxes(plot, cells))
            OfficeOpenXmlChartFidelityScope.Record("All points are placed on the primary category axis, although the secondary one places them differently.");
        if (IsDateAxis(axis, plot, cells)) details = details with { DateAxis = ReadDateAxis(axis, cells) };
        return details with { Date1904 = Uses1904Dates(plot), CategoryFormats = OfficeOpenXmlChartSourceFormats.Read(categories, cells),
            CategoryLevels = ReadLevels(axis, categories), DataTable = ReadTable(plot.Child(NsC, "dTable"), scheme) };
    }

    /// <summary>Whether the points are placed by date.</summary>
    internal static bool HasDateAxis(OfficeXmlNode plot, OfficeOpenXmlChartSourceFormats.CellReader? cells = null) => IsDateAxis(PrimaryCategoryAxis(plot), plot, cells);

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

    /// <summary>
    /// Whether Strict refuses the category axes because a stored date axis places the points differently than the other
    /// axis. Ordinary axes, of which Office turns only one into a date axis, and missing dates are drawn and reported.
    /// </summary>
    internal static bool HasConflictingDateAxes(OfficeXmlNode plot) => plot.Child(NsC, "dateAx").Exists && HasUnsupportedDateAxes(plot) &&
        !OfficeOpenXmlChartCacheReader.ReadCachedStrings(FirstCategories(plot), MaximumDates).Any(string.IsNullOrWhiteSpace);

    // Whether the category axes place the same points differently. All points are drawn on the primary one.
    private static bool HasUnsupportedDateAxes(OfficeXmlNode plot, OfficeOpenXmlChartSourceFormats.CellReader? cells = null) {
        List<OfficeXmlNode> axes = CategoryAxes(plot);
        OfficeXmlNode categories = FirstCategories(plot, cells);
        if (axes.Count < 2) return false;
        List<OfficeXmlNode> dateAxes = axes.Where(axis => IsDateAxis(axis, plot, cells)).ToList();
        if (dateAxes.Count == 0) return false;
        if (dateAxes.Count == axes.Count)
            return axes.Select(axis => (axis.ChildVal(NsC, "baseTimeUnit"), axis.Child(NsC, "scaling").Child(NsC, "min").DoubleVal(),
                axis.Child(NsC, "scaling").Child(NsC, "max").DoubleVal())).Distinct().Skip(1).Any();
        // A date axis beside an ordinary one agrees with it only when its dates follow each other without gaps.
        IReadOnlyList<string> dates = OfficeOpenXmlChartCacheReader.ReadCachedStrings(categories, MaximumDates);
        return dateAxes.Any(axis => OfficeChartDrawingRenderer.DateSlots.Create(ReadDateAxis(axis, cells), dates, Uses1904Dates(plot)) is { } slots &&
            (slots.Count != dates.Count || slots.Slots.Where((slot, index) => slot != index).Any()));
    }

    /// <summary>
    /// Whether Office places the points of a category axis by date. An automatic axis does when every category of the
    /// first series is a number shown as a date, whichever of the two elements stores it; a date axis that is not
    /// automatic does with any numbers. Radar charts have no date axis.
    /// </summary>
    private static bool IsDateAxis(OfficeXmlNode axis, OfficeXmlNode plot, OfficeOpenXmlChartSourceFormats.CellReader? cells) {
        OfficeXmlNode categories = FirstSeries(plot, cells).Child(NsC, "cat");
        if (axis.IsNone || plot.Child(NsC, "radarChart").Exists || !HasNumericCategories(categories, cells)) return false;
        bool automatic = axis.Child(NsC, "auto") is not { IsNone: false } setting || setting.BoolVal() != false;
        return automatic
            ? OfficeOpenXmlChartSourceFormats.Read(categories, cells) is { } formats &&
                new[] { formats.Shared }.Concat(formats.Points?.Values ?? Enumerable.Empty<string?>()).Distinct()
                    .All(OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.HasCalendarDate)
            : axis.IsChart("dateAx");
    }

    private static bool Uses1904Dates(OfficeXmlNode plot) =>
        plot.Parent.Parent.Child(NsC, "date1904") is { IsNone: false } setting && setting.BoolVal() != false;

    // An automatic date axis stored as a category axis counts its label step in days, months or years.
    private static OfficeChartDateAxis ReadDateAxis(OfficeXmlNode axis, OfficeOpenXmlChartSourceFormats.CellReader? cells) => new(ReadUnit(axis, "baseTimeUnit"),
        axis.Child(NsC, "majorUnit").DoubleVal() ?? axis.Child(NsC, "tickLblSkip").UIntVal(), ReadUnit(axis, "majorTimeUnit"),
        ReadNumberFormat(axis, cells) ?? (OfficeOpenXmlChartSourceFormats.FollowsCells(axis)
            ? OfficeOpenXmlChartSourceFormats.Read(FirstCategories(axis.Parent, cells), cells)?.Shared : null)) {
        MinorUnit = axis.Child(NsC, "minorUnit").DoubleVal(),
        MinorTimeUnit = ReadUnit(axis, "minorTimeUnit"),
        Minimum = axis.Child(NsC, "scaling").Child(NsC, "min").DoubleVal(),
        Maximum = axis.Child(NsC, "scaling").Child(NsC, "max").DoubleVal()
    };

    /// <summary>
    /// Reads the number format of the category labels. It is null for the General format, for text, and for cells of
    /// several formats, whose labels each follow their own cell.
    /// </summary>
    internal static string? ReadNumberFormat(OfficeXmlNode axis, OfficeOpenXmlChartSourceFormats.CellReader? cells = null) {
        if (!axis.IsChart("catAx") && !axis.IsChart("dateAx")) return null;
        OfficeChartSourceFormats? formats = OfficeOpenXmlChartSourceFormats.Read(FirstCategories(axis.Parent, cells), cells);
        // Text does not change with a number format, except for numbers stored as text.
        if (formats == null && HasOnlyWords(FirstCategories(axis.Parent, cells))) return null;
        bool follows = OfficeOpenXmlChartSourceFormats.FollowsCells(axis);
        string? format = follows ? formats?.Shared : axis.Child(NsC, "numFmt").Attribute("formatCode");
        if (follows && formats?.Points != null) {
            foreach (string code in formats.Distinct()) RecordUndrawable(code);
            return null;
        }
        if (!RecordUndrawable(format) && !OfficeOpenXmlChartSourceFormats.IsGeneral(format)) return format;
        // General replaces the formats of the cells.
        return follows || formats == null || !formats.Distinct().Any() ? null : "General";
    }

    internal static string? ReadPrimaryNumberFormat(OfficeXmlNode plot) => ReadNumberFormat(PrimaryCategoryAxis(plot));

    private static bool RecordUndrawable(string? format) {
        if (OfficeOpenXmlChartSecondaryAxis.IsDrawableNumberFormat(format)) return false;
        OfficeOpenXmlChartFidelityScope.Record("The axis number format '" + format + "' is drawn as General.");
        return true;
    }

    private static bool HasOnlyWords(OfficeXmlNode categories) {
        List<OfficeXmlNode> points = categories.Child(NsC, "strRef").Child(NsC, "strCache").Children(NsC, "pt").ToList();
        return points.Count > 0 && points.All(point => !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(point.ChildText(NsC, "v"),
            System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double _));
    }

    // Office leaves out series whose cells are all hidden, and their categories with them.
    private static OfficeXmlNode FirstSeries(OfficeXmlNode plot, OfficeOpenXmlChartSourceFormats.CellReader? cells) => plot.Children().ToList()
        .Where(group => group.LocalName.EndsWith("Chart", StringComparison.Ordinal))
        .SelectMany(group => group.Children(NsC, "ser").ToList()).FirstOrDefault(series => cells?.Plots(series) != false);

    private static OfficeXmlNode FirstCategories(OfficeXmlNode plot, OfficeOpenXmlChartSourceFormats.CellReader? cells = null) => plot.Children().ToList()
        .Where(group => group.LocalName.EndsWith("Chart", StringComparison.Ordinal))
        .SelectMany(group => group.Children(NsC, "ser").ToList()).Where(series => cells?.Plots(series) != false).Select(series => series.Child(NsC, "cat")).FirstOrDefault(item => item.Exists);

    private static bool HasNumericCategories(OfficeXmlNode categories, OfficeOpenXmlChartSourceFormats.CellReader? cells) =>
        categories.Child(NsC, "numRef").Child(NsC, "numCache").Exists || categories.Child(NsC, "numLit").Exists ||
        cells != null && OfficeOpenXmlChartSourceFormats.HasTextReference(categories) && cells.Read(categories) != null;

    private static OfficeChartDateUnit? ReadUnit(OfficeXmlNode axis, string name) => axis.ChildVal(NsC, name) switch {
        "days" => OfficeChartDateUnit.Days,
        "months" => OfficeChartDateUnit.Months,
        "years" => OfficeChartDateUnit.Years,
        _ => null
    };

    internal static OfficeChartCategoryLevels? ReadLevels(OfficeXmlNode axis, OfficeXmlNode categories) {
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
