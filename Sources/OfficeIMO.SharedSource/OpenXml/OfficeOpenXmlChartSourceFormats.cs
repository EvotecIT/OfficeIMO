using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads the number formats of the cells a chart plots, which axes and labels without a format of their own show.</summary>
internal static class OfficeOpenXmlChartSourceFormats {
    /// <summary>The cells behind the data sources of a chart.</summary>
    /// <param name="Read">Reads the formats of a data source such as <c>c:val</c> from its cells; null leaves them to the chart's cache.</param>
    /// <param name="IsHidden">Whether all cells of a data source are hidden, so that nothing of it is plotted.</param>
    internal sealed record CellReader(Func<OfficeXmlNode, OfficeChartSourceFormats?> Read, Func<OfficeXmlNode, bool> IsHidden) {
        internal bool Plots(OfficeXmlNode series) =>
            !IsHidden(series.Child(NsC, "val") is { IsNone: false } values ? values : series.Child(NsC, "yVal"));
    }

    /// <summary>The formats of a numeric data source; null when it holds text or nothing.</summary>
    internal static OfficeChartSourceFormats? Read(OfficeXmlNode source, CellReader? cells = null) {
        if (cells != null && (source.Child(NsC, "numRef").Exists || HasTextReference(source)) && cells.Read(source) is { } live) return live;
        OfficeXmlNode cache = GetCache(source);
        if (cache.IsNone) return null;
        string? common = Normalize(cache.ChildText(NsC, "formatCode"));
        // The common code counts only for points without their own, so it is dropped when every point has one.
        var formats = new Dictionary<int, string?>();
        int position = 0, first = int.MaxValue;
        foreach (OfficeXmlNode point in cache.Children(NsC, "pt")) {
            int index = point.UIntAttr("idx") is uint stored && stored <= int.MaxValue ? (int)stored : position;
            formats[index] = point.Attribute("formatCode") is string own ? Normalize(own) : common;
            first = Math.Min(first, index);
            position++;
        }
        if (position == 0) return new OfficeChartSourceFormats(common);
        string? shared = formats[first];
        Dictionary<int, string?> points = formats.Where(item => !string.Equals(item.Value, shared, StringComparison.Ordinal)).ToDictionary(item => item.Key, item => item.Value);
        return new OfficeChartSourceFormats(shared, points.Count == 0 ? null : points);
    }

    /// <summary>
    /// The formats of the values of a series. Office draws a missing point as zero in the General format, neither in
    /// the common format of the cache nor in that of another point.
    /// </summary>
    internal static OfficeChartSourceFormats? ReadValues(OfficeXmlNode source, CellReader? cells) {
        OfficeChartSourceFormats? formats = Read(source, cells);
        if (cells != null || formats?.Shared == null ||
            OfficeOpenXmlChartPlotSemantics.ReadBlankDisplay(source.Parent.Parent.Parent.Parent) != OfficeChartBlankDisplay.Zero) return formats;
        OfficeXmlNode cache = GetCache(source);
        List<OfficeXmlNode> stored = cache.Children(NsC, "pt").ToList();
        // The chart readers refuse longer caches on their own.
        if (cache.Child(NsC, "ptCount").UIntVal() is not uint count || count <= stored.Count || count > 1_000_000U) return formats;
        var present = new HashSet<int>(stored.Select((point, position) => (int)Math.Min(point.UIntAttr("idx") ?? (uint)position, int.MaxValue)));
        Dictionary<int, string?> points = formats.Points?.ToDictionary(item => item.Key, item => item.Value) ?? new Dictionary<int, string?>();
        for (int index = 0; index < (int)count; index++)
            if (!present.Contains(index)) points[index] = null;
        return new OfficeChartSourceFormats(formats.Shared, points);
    }

    /// <summary>
    /// Whether categories refer to their cells as text. Office goes by the cells: numbers and dates in them keep their format.
    /// </summary>
    internal static bool HasTextReference(OfficeXmlNode source) => source.IsChart("cat") && source.Child(NsC, "strRef").Exists;

    private static OfficeXmlNode GetCache(OfficeXmlNode source) {
        OfficeXmlNode cache = source.Child(NsC, "numRef").Child(NsC, "numCache");
        return cache.IsNone ? source.Child(NsC, "numLit") : cache;
    }

    /// <summary>Whether the chart stores a number format other than General for points of a data source.</summary>
    internal static bool HasCachedFormat(OfficeXmlNode source) {
        OfficeXmlNode cache = GetCache(source);
        return !IsGeneral(cache.ChildText(NsC, "formatCode")) || cache.Children(NsC, "pt").ToList().Any(point => !IsGeneral(point.Attribute("formatCode")));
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
    /// The format a value axis takes from its cells: that of the first point of the first plotted series on it, or whole
    /// percentages when that series is stacked to 100 %. Office ignores the code stored with a linked axis, also when
    /// the points have no format.
    /// </summary>
    internal static string? ReadValueAxis(OfficeXmlNode axis, CellReader? cells) {
        uint? id = axis.Child(NsC, "axId").UIntVal();
        OfficeXmlNode plot = axis.Parent;
        if (!id.HasValue || !plot.IsChart("plotArea")) return null;
        foreach (OfficeXmlNode group in plot.Children()) {
            if (!group.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
            List<uint?> ids = group.Children(NsC, "axId").ToList().Select(reference => reference.UIntVal()).ToList();
            OfficeXmlNode series = group.Children(NsC, "ser").ToList().FirstOrDefault(item => cells?.Plots(item) != false);
            if (!ids.Contains(id) || series.IsNone) continue;
            if (group.ChildVal(NsC, "grouping") == "percentStacked") return "0%";
            bool scatter = group.IsChart("scatterChart") || group.IsChart("bubbleChart");
            OfficeXmlNode source = series.Child(NsC, !scatter ? "val" : ids[0] == id ? "xVal" : "yVal");
            if (cells != null && source.Child(NsC, "numRef").Exists && cells.Read(source) is { } live) return live[0];
            // Without its first point the axis shows the common code of the points.
            OfficeXmlNode cache = GetCache(source);
            OfficeXmlNode first = cache.Children(NsC, "pt").ToList().FirstOrDefault(point => point.UIntAttr("idx") == 0U);
            return Normalize(first.Attribute("formatCode") ?? cache.ChildText(NsC, "formatCode"));
        }
        return null;
    }

    /// <summary>Reports formats of plotted cells that the renderer cannot reproduce.</summary>
    internal static void QualifyLabels(OfficeXmlNode plot, bool values, bool categories, bool xValues, bool sizes, CellReader? cells = null) {
        var reported = new HashSet<string>(StringComparer.Ordinal);
        foreach (OfficeXmlNode group in plot.Children()) {
            if (!group.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
            foreach (OfficeXmlNode series in group.Children(NsC, "ser")) {
                if (values) Qualify(series.Child(NsC, "val"));
                if (values) Qualify(series.Child(NsC, "yVal"));
                if (categories) Qualify(series.Child(NsC, "cat"));
                // A format of the labels themselves also applies to X values and bubble sizes.
                if (xValues) Qualify(series.Child(NsC, "xVal"));
                if (sizes) Qualify(series.Child(NsC, "bubbleSize"));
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
