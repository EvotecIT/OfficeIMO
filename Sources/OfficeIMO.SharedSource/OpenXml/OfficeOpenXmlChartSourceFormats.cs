using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads the number formats of the cells a chart plots, which axes and labels without a format of their own show.</summary>
internal static class OfficeOpenXmlChartSourceFormats {
    /// <summary>Reads the formats of a data source such as <c>c:val</c> from its cells; null leaves them to the chart's cache.</summary>
    internal delegate OfficeChartSourceFormats? CellReader(OfficeXmlNode source);

    /// <summary>The formats of a numeric data source; null when it holds text or nothing.</summary>
    internal static OfficeChartSourceFormats? Read(OfficeXmlNode source, CellReader? cells = null) {
        OfficeXmlNode cache = source.Child(NsC, "numRef").Child(NsC, "numCache");
        if (cache.IsNone) cache = source.Child(NsC, "numLit");
        if (cells != null && source.Child(NsC, "numRef").Exists && cells(source) is { } live) return live;
        if (cache.IsNone) return null;
        string? common = Normalize(cache.ChildText(NsC, "formatCode"));
        string? shared = null;
        Dictionary<int, string?>? points = null;
        int position = 0;
        // The common code counts only for points without their own, so it is dropped when every point has one.
        foreach (OfficeXmlNode point in cache.Children(NsC, "pt")) {
            string? format = point.Attribute("formatCode") is string own ? Normalize(own) : common;
            int index = point.UIntAttr("idx") is uint stored && stored <= int.MaxValue ? (int)stored : position;
            if (position++ == 0) shared = format;
            else if (!string.Equals(format, shared, StringComparison.Ordinal)) (points ??= new Dictionary<int, string?>())[index] = format;
        }
        return new OfficeChartSourceFormats(position == 0 ? common : shared, points);
    }

    /// <summary>A blank code and General both stand for the General format, which is null.</summary>
    internal static string? Normalize(string? format) => IsGeneral(format) ? null : format;

    internal static bool IsGeneral(string? format) =>
        string.IsNullOrWhiteSpace(format) || string.Equals(format!.Trim(), "General", StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether an axis or label set shows the format of its cells. Office also does so without a stored format.</summary>
    internal static bool FollowsCells(OfficeXmlNode owner) {
        OfficeXmlNode numbering = owner.Child(NsC, "numFmt");
        return numbering.IsNone || numbering.BoolAttr("sourceLinked") == true || string.IsNullOrWhiteSpace(numbering.Attribute("formatCode"));
    }

    /// <summary>
    /// The format a value axis takes from its cells: that of the first point of the first series on it, or whole
    /// percentages when that series is stacked to 100 %.
    /// </summary>
    internal static string? ReadValueAxis(OfficeXmlNode axis, CellReader? cells) {
        uint? id = axis.Child(NsC, "axId").UIntVal();
        OfficeXmlNode plot = axis.Parent;
        if (!id.HasValue || !plot.IsChart("plotArea")) return null;
        foreach (OfficeXmlNode group in plot.Children()) {
            if (!group.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
            List<uint?> ids = group.Children(NsC, "axId").ToList().Select(reference => reference.UIntVal()).ToList();
            OfficeXmlNode series = group.Child(NsC, "ser");
            if (!ids.Contains(id) || series.IsNone) continue;
            if (group.ChildVal(NsC, "grouping") == "percentStacked") return "0%";
            bool scatter = group.IsChart("scatterChart") || group.IsChart("bubbleChart");
            return Read(series.Child(NsC, !scatter ? "val" : ids[0] == id ? "xVal" : "yVal"), cells)?.Shared;
        }
        return null;
    }

    /// <summary>Reports formats of plotted cells that the renderer cannot reproduce.</summary>
    internal static void QualifyLabels(OfficeXmlNode plot, bool values, bool categories, CellReader? cells = null) {
        var reported = new HashSet<string>(StringComparer.Ordinal);
        foreach (OfficeXmlNode group in plot.Children()) {
            if (!group.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
            foreach (OfficeXmlNode series in group.Children(NsC, "ser")) {
                if (values) Qualify(series.Child(NsC, "val"));
                if (values) Qualify(series.Child(NsC, "yVal"));
                if (categories) Qualify(series.Child(NsC, "cat"));
                if (categories) Qualify(series.Child(NsC, "xVal"));
            }
        }

        void Qualify(OfficeXmlNode source) {
            if (Read(source, cells) is not { } formats) return;
            foreach (string format in formats.Distinct())
                if (reported.Add(format) && !OfficeOpenXmlChartSecondaryAxis.IsDrawableNumberFormat(format))
                    OfficeOpenXmlChartFidelityScope.Record("The data label number format '" + format + "' is drawn as General.");
        }
    }
}
