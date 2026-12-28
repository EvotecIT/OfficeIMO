using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    internal static partial class ExcelChartUtils {
        // Bubble series have independent X/Y/size ranges, not a rectangular category/value range.
        private static ExcelChartData? TryReadBubbleChartData(OfficeXmlNode plot, OfficeXmlNode bubble,
            ExcelSheet sheet, ChartDataPointBudget budget) {
            if (plot.Children(C, "bubbleChart").Count != 1) return null;
            foreach (OfficeXmlNode element in plot.Children()) {
                if (element != bubble && TryGetChartElementType(element, out _)) return null;
            }

            var source = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode item in bubble.Children(C, "ser")) {
                source.Add(item);
                if (source.Count > MaxChartDataPoints) break;
            }
            if (source.Count == 0 || source.Count > MaxChartDataPoints) return null;
            var orders = new HashSet<uint>();
            foreach (var item in source) {
                uint? order = item.Child(C, "order").UInt32Val();
                if (!order.HasValue || !orders.Add(order.Value)) return null;
            }

            var series = new List<ExcelChartSeries>(source.Count);
            OfficeChartAxisGroup axisGroup = GetChartAxisGroup(plot, bubble);
            IReadOnlyList<string>? categories = null;
            foreach (OfficeXmlNode item in source.OrderBy(item => item.Child(C, "order").UInt32Val()!.Value)) {
                // Excel leaves a point without X or Y out, and draws no bubble without a size.
                if (!TryReadBubbleNumbers(item.Child(C, "yVal"), sheet, budget, double.NaN, out var y, mayBeEmpty: true)) return null;
                OfficeXmlNode xSource = item.Child(C, "xVal"), sizeSource = item.Child(C, "bubbleSize");
                IReadOnlyList<string>? names = null;
                IReadOnlyList<double>? x, sizes;
                if (CountsBubbles(xSource)) {
                    // Without numbers the points are counted; their names only appear in the legend.
                    x = Enumerable.Range(1, y!.Count).Select(position => (double)position).ToArray();
                    OfficeXmlNode reference = xSource.Child(C, "strRef");
                    if (!TryReadReferencedTextValues(sheet, reference.ChildText(C, "f"), budget, out names)) {
                        // A name missing from the cache leaves its position empty.
                        IReadOnlyList<string> cached = OfficeOpenXmlChartCacheReader.ReadCachedStrings(xSource, MaxChartDataPoints);
                        if (cached.Count > 0 && budget.TryCharge(cached.Count)) names = cached.Select(Utilities.ExcelSanitizer.DecodeXString).ToArray();
                    }
                } else if (!TryReadBubbleNumbers(xSource, sheet, budget, double.NaN, out x)) return null;
                if (!sizeSource.Child(C, "numRef").Exists && !sizeSource.Child(C, "numLit").Exists) sizes = new double[y!.Count];
                else if (!TryReadBubbleNumbers(sizeSource, sheet, budget, 0D, out sizes)) return null;
                categories ??= names ?? x!.Select(NameBubble).ToArray();
                string name = TryReadSeriesName(item, sheet, out string? resolved) && !string.IsNullOrWhiteSpace(resolved)
                    ? resolved! : "Series " + (series.Count + 1).ToString(CultureInfo.InvariantCulture);
                series.Add(new ExcelChartSeries(name, y!, x!, OfficeChartType.Bubble, axisGroup)
                    .WithImageExportStyle(null, null, null, null, true, false, null, null, null, null)
                    .WithBubbleSizes(sizes!));
            }
            if (series.All(static item => item.Values.All(double.IsNaN))) return null;
            return categories == null ? null : new ExcelChartData(categories, series);
        }

        /// <summary>Whether the bubbles of a series are counted, because their X source holds no numbers.</summary>
        private static bool CountsBubbles(OfficeXmlNode xSource) => !xSource.Child(C, "numRef").Exists && !xSource.Child(C, "numLit").Exists;

        private static string NameBubble(double x) => double.IsNaN(x) ? string.Empty : x.ToString(CultureInfo.InvariantCulture);

        /// <summary>Ends every bubble series with its shortest list. Sizes past it stay, since they count for the largest bubble.</summary>
        internal static ExcelChartData PairBubbles(ExcelChartData data) {
            if (data.Series.All(item => item.BubbleSizes == null)) return data;
            var series = data.Series.Select(item => {
                if (item.BubbleSizes == null || item.XValues == null) return item;
                int count = Math.Min(item.Values.Count, Math.Min(item.XValues.Count, item.BubbleSizes.Count));
                return item.Values.Count == count && item.XValues.Count == count ? item
                    : item.WithValuesAndXValues(item.Values.Take(count).ToArray(), item.XValues.Take(count).ToArray());
            }).ToArray();
            ExcelChartSeries named = series.FirstOrDefault(item => item.Values.Count > 0) ?? series[0];
            string[] categories = named.XValues == null ? data.Categories.ToArray()
                : named.XValues.Select((value, point) => point < data.Categories.Count ? data.Categories[point] : NameBubble(value)).ToArray();
            return new ExcelChartData(categories, series);
        }

        private static bool TryReadBubbleNumbers(OfficeXmlNode container, ExcelSheet sheet,
            ChartDataPointBudget budget, double missing, out IReadOnlyList<double>? values, bool mayBeEmpty = false) {
            values = null;
            if (container.IsNone) return false;
            OfficeXmlNode reference = container.Child(C, "numRef");
            if (TryReadReferencedNumbers(sheet, reference.ChildText(C, "f"), budget, missing, out values))
                return (mayBeEmpty || values!.Any(value => !double.IsNaN(value))) && !values!.Any(double.IsInfinity);

            OfficeXmlNode cache = container.Child(C, "numLit");
            if (cache.IsNone) cache = reference.Child(C, "numCache");
            if (cache.IsNone) return false;
            var points = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode point in cache.Children(C, "pt")) {
                points.Add(point);
                if (points.Count > MaxChartDataPoints) break;
            }
            uint count = cache.Child(C, "ptCount").UInt32Val() ?? (uint)points.Count;
            if (points.Count == 0 || count < points.Count || !budget.TryCharge(count)) return false;
            var parsed = new double[count];
            var seen = new bool[count];
            foreach (OfficeXmlNode point in points) {
                uint? index = point.UInt32Attribute("idx");
                if (!index.HasValue || index.Value >= count || seen[index.Value] ||
                    !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(point.ChildText(C, "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ||
                    double.IsNaN(value) || double.IsInfinity(value)) return false;
                seen[index.Value] = true;
                parsed[index.Value] = value;
            }
            for (int index = 0; index < parsed.Length; index++) if (!seen[index]) parsed[index] = missing;
            values = parsed;
            return true;
        }
    }
}
