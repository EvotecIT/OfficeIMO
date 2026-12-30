using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Tells which series, trendlines and points a chart leaves out of its legend.</summary>
/// <remarks><c>c:legendEntry</c> names an entry by its place in the legend as Office lists it. Chart groups follow each
/// other as they are stored. Clustered bars are listed from the last series to the first, and so are stacks when the legend
/// stands beside the plot. Trendlines come after all series. Pies, and a single series whose points differ in color, list
/// points instead.</remarks>
internal sealed class OfficeOpenXmlChartLegendEntries {
    // No legend has room for more points, and a file can claim any number of them.
    private const uint MaximumHiddenPoints = 1000U;

    // Series by c:idx, with the place of a trendline among those of its series or -1 for the series itself.
    private readonly List<(uint Series, int Trendline)> _entries = new();
    private readonly HashSet<uint> _hidden;
    private readonly HashSet<(uint Series, int Trendline)> _hiddenEntries = new();
    // The only series of a chart whose legend lists points, and how many it has.
    private readonly (uint Series, uint Points)? _pointSeries;

    private OfficeOpenXmlChartLegendEntries(OfficeXmlNode chart) {
        _hidden = ReadHidden(chart);
        OfficeXmlNode plot = chart.Child(NsC, "plotArea");
        List<OfficeXmlNode> layers = plot.Children().ToList().Where(layer => layer.NamespaceId == NsC && layer.LocalName.EndsWith("Chart", StringComparison.Ordinal)).ToList();
        ListsBands = layers.Any(layer => layer.LocalName is "surfaceChart" or "surface3DChart");
        ListsPoints = layers.Any(layer => layer.LocalName is "pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart") ||
            OfficeOpenXmlChartPlotSemantics.ListsPointsInLegend(plot);
        if (ListsPoints && layers.SelectMany(layer => layer.Children(NsC, "ser").ToList()).Take(2).ToList() is { Count: 1 } only)
            _pointSeries = (ReadIndex(only[0]), new[] { "cat", "val", "xVal", "yVal" }.SelectMany(name => only[0].Child(NsC, name).ContentDescendants(NsC, "ptCount"))
                .Select(count => count.UIntVal() ?? 0U).DefaultIfEmpty(0U).Max());
        if (ListsBands || ListsPoints) return;

        bool beside = chart.Child(NsC, "legend").ChildVal(NsC, "legendPos") is not ("t" or "b");
        foreach (OfficeXmlNode layer in layers) {
            List<OfficeXmlNode> series = layer.Children(NsC, "ser").ToList();
            if (ListsLastSeriesFirst(layer, plot, beside)) series.Reverse();
            _entries.AddRange(series.Select(item => (ReadIndex(item), -1)));
        }
        foreach (OfficeXmlNode series in layers.SelectMany(layer => layer.Children(NsC, "ser").ToList())) {
            int count = series.Children(NsC, "trendline").ToList().Count;
            for (int place = 0; place < count; place++) _entries.Add((ReadIndex(series), place));
        }
        foreach (uint index in _hidden) if (index < _entries.Count) _hiddenEntries.Add(_entries[(int)index]);
    }

    /// <summary>Whether the legend lists points instead of series.</summary>
    internal bool ListsPoints { get; }

    /// <summary>Whether the legend lists the bands of a surface.</summary>
    internal bool ListsBands { get; }

    internal static OfficeOpenXmlChartLegendEntries Read(OfficeXmlNode chart) => new(chart);

    /// <summary>The places in the legend that <c>c:delete</c> leaves out.</summary>
    internal static HashSet<uint> ReadHidden(OfficeXmlNode chart) => new(chart.Child(NsC, "legend").Children(NsC, "legendEntry").ToList()
        .Where(entry => entry.Child(NsC, "delete") is { IsNone: false } delete && delete.BoolVal() != false)
        .Select(entry => entry.Child(NsC, "idx").UIntVal()).Where(index => index.HasValue).Select(index => index!.Value));

    /// <summary>The points that a legend listing points leaves out.</summary>
    internal static int[] ReadHiddenPoints(OfficeXmlNode chart) =>
        ReadHidden(chart).Where(index => index <= int.MaxValue).Select(index => (int)index).OrderBy(index => index).ToArray();

    /// <summary>Whether the legend leaves out a series, given by its <c>c:idx</c>.</summary>
    internal bool HidesSeries(uint series) => _hiddenEntries.Contains((series, -1));

    /// <summary>Whether the legend has no entry for a trendline of a series.</summary>
    internal bool HidesTrendline(OfficeXmlNode series, int place = 0) => ListsPoints || _hiddenEntries.Contains((ReadIndex(series), place));

    /// <summary>Leaves out the given series, and shows all others. Trendlines stay as they are unless they are given as well.</summary>
    internal static void Hide(OfficeXmlNode chart, Func<uint, bool> hidesSeries, Func<uint, int, bool>? hidesTrendline = null) {
        OfficeOpenXmlChartLegendEntries current = Read(chart);
        Write(chart.Child(NsC, "legend"), current._entries.Select((entry, index) => (entry, index))
            .Where(item => item.entry.Trendline < 0 ? hidesSeries(item.entry.Series)
                : hidesTrendline?.Invoke(item.entry.Series, item.entry.Trendline) ?? current._hidden.Contains((uint)item.index))
            .Select(item => (uint)item.index));
    }

    /// <summary>Leaves entries out by their place in the legend, and shows all others.</summary>
    internal static void Write(OfficeXmlNode legend, IEnumerable<uint> hidden) {
        if (legend.IsNone) return;
        var remaining = new SortedSet<uint>(hidden);
        foreach (OfficeXmlNode entry in legend.Children(NsC, "legendEntry").ToList()) {
            bool hide = entry.Child(NsC, "idx").UIntVal() is uint index && remaining.Remove(index);
            entry.RemoveChildren(NsC, "delete");
            if (hide) SetOrdered(entry, entry.CreateVal(NsC, "delete", Text(true)), CLegendEntryView.Order);
            else if (entry.Children().ToList().All(child => child.Is(NsC, "idx"))) entry.Remove();
        }
        foreach (uint index in remaining) {
            OfficeXmlNode entry = legend.CreateElement(NsC, "legendEntry");
            entry.AppendVal(NsC, "idx", Text(index));
            entry.AppendVal(NsC, "delete", Text(true));
            Insert(legend, entry);
        }
    }

    /// <summary>Changes a chart and keeps every entry with its series or trendline, also where the legend lists them in another order.</summary>
    internal static void Keep(OfficeXmlNode chart, Action change) {
        OfficeOpenXmlChartLegendEntries entries = Read(chart);
        change();
        entries.Renumber(chart);
    }

    /// <summary>Keeps every entry with its series or trendline after a change that lists them in another order.</summary>
    internal void Renumber(OfficeXmlNode chart) {
        OfficeXmlNode legend = chart.Child(NsC, "legend");
        List<OfficeXmlNode> stored = legend.Children(NsC, "legendEntry").ToList();
        if (stored.Count == 0) return;
        OfficeOpenXmlChartLegendEntries current = Read(chart);
        if (ListsBands && current.ListsBands || ListsPoints && current.ListsPoints ||
            _entries.Count > 0 && _entries.SequenceEqual(current._entries)) return;
        // A series without any entry has none either once it is listed itself instead of its points, or the other way round.
        if (_pointSeries is { Points: > 0 } points && !current.ListsBands && !current.ListsPoints) {
            bool none = Enumerable.Range(0, (int)Math.Min(points.Points, int.MaxValue)).All(point => _hidden.Contains((uint)point));
            foreach (OfficeXmlNode entry in stored) entry.Remove();
            Hide(chart, series => none && series == points.Series, (_, _) => false);
            return;
        }
        if (current._pointSeries is { } listed && HidesSeries(listed.Series)) {
            foreach (OfficeXmlNode entry in stored) entry.Remove();
            Write(legend, Enumerable.Range(0, (int)Math.Min(listed.Points, MaximumHiddenPoints)).Select(point => (uint)point));
            return;
        }
        var places = new Dictionary<(uint, int), int>();
        for (int index = current._entries.Count - 1; index >= 0; index--) places[current._entries[index]] = index;
        foreach (OfficeXmlNode entry in stored) entry.Remove();
        foreach ((OfficeXmlNode entry, int index) in stored
            .Select(entry => (entry, entry.Child(NsC, "idx").UIntVal() is uint place && place < _entries.Count
                && places.TryGetValue(_entries[(int)place], out int moved) ? moved : -1))
            .Where(item => item.Item2 >= 0).OrderBy(item => item.Item2)) {
            entry.Child(NsC, "idx").SetAttribute("val", Text((uint)index));
            Insert(legend, entry);
        }
    }

    private static void Insert(OfficeXmlNode legend, OfficeXmlNode entry) {
        uint index = entry.Child(NsC, "idx").UIntVal() ?? 0U;
        OfficeXmlNode next = legend.Children().ToList().FirstOrDefault(child => !child.Is(NsC, "legendPos") &&
            !(child.Is(NsC, "legendEntry") && child.Child(NsC, "idx").UIntVal() < index));
        legend.InsertBefore(entry, next);
    }

    private static uint ReadIndex(OfficeXmlNode series) => series.Child(NsC, "idx").UIntVal() ?? 0U;

    private static bool ListsLastSeriesFirst(OfficeXmlNode layer, OfficeXmlNode plot, bool beside) {
        bool stacked = layer.ChildVal(NsC, "grouping") is "stacked" or "percentStacked";
        if (layer.LocalName is not ("barChart" or "bar3DChart") || layer.ChildVal(NsC, "barDir") != "bar") return stacked && beside;
        if (stacked) return false;
        var axes = new HashSet<string?>(layer.Children(NsC, "axId").ToList().Select(axis => axis.Val()));
        return !plot.Children().ToList().Any(axis => (axis.Is(NsC, "catAx") || axis.Is(NsC, "dateAx")) && axes.Contains(axis.ChildVal(NsC, "axId")) &&
            axis.Child(NsC, "scaling").ChildVal(NsC, "orientation") == "maxMin");
    }
}
