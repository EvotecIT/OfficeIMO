using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeOpenXmlChartSeriesReader {
        internal static Result? ReadBubbles(IEnumerable<OfficeXmlNode> elements,
            OfficeXmlNode colorScheme, int maximumPoints, bool forDataUpdate = false,
            bool validatePlot = true, ProjectionBudget? projectionBudget = null, int maximumPointOverrides = 1_000_000,
            SourceVisibility? visibility = null) {
            var source = OfficeOpenXmlChartCacheReader.GetBoundedCachedPoints(elements, maximumPoints);
            if (source.Count == 0) return null;
            if (validatePlot) ValidateSeriesPlotBudget(source[0], maximumPoints);
            projectionBudget ??= new ProjectionBudget(maximumPoints);
            if (!forDataUpdate) {
                var orders = new HashSet<uint>();
                foreach (var item in source) {
                    uint? order = item.Child(NsC, "order").UIntVal();
                    if (!order.HasValue || !orders.Add(order.Value)) return null;
                }
                source = source.OrderBy(item => item.Child(NsC, "order").UIntVal()!.Value).ToList();
            }
            var series = new List<Series>();
            IReadOnlyList<string>? categories = null;
            for (int index = 0; index < source.Count; index++) {
                var element = source[index];
                if (!forDataUpdate && !element.Child(NsC, "trendline").IsNone)
                    OfficeOpenXmlChartFidelityScope.Approximate("Trendlines on bubble charts cannot be projected.",
                        "Trendlines on bubble charts are left out.");
                if (!forDataUpdate && (
                    HasUnsupportedSeriesStyle(element.Child(NsC, "spPr"), colorScheme) || HasUnresolvedSeriesColor(element.Child(NsC, "spPr"), colorScheme) ||
                    OfficeOpenXmlChartPointStyles.GetBoundedPoints(element, maximumPointOverrides).Any(point =>
                        HasUnsupportedPointStyle(point.Child(NsC, "spPr"), colorScheme) || HasUnresolvedPointColor(point.Child(NsC, "spPr"), colorScheme)))) return null;
                OfficeXmlNode xSource = element.Child(NsC, "xVal");
                OfficeXmlNode ySource = element.Child(NsC, "yVal");
                OfficeXmlNode sizeSource = element.Child(NsC, "bubbleSize");
                IReadOnlyList<double> x, y, sizes;
                IReadOnlyList<string>? names = null;
                int cachedPoints;
                if (forDataUpdate) {
                    if (!TryReadCachedBubbleNumbers(xSource, null, maximumPoints, out x) ||
                        !TryReadCachedBubbleNumbers(ySource, null, maximumPoints, out y) ||
                        !TryReadCachedBubbleNumbers(sizeSource, null, maximumPoints, out sizes) ||
                        sizes.Any(size => size < 0D) || x.Count != y.Count || x.Count != sizes.Count) return null;
                    cachedPoints = y.Count;
                } else {
                    // Office leaves a point without X or Y out, and draws no bubble without a size.
                    if (!TryReadCachedBubbleNumbers(ySource, double.NaN, maximumPoints, out y)) return null;
                    bool hasX = CachePoints(xSource, numeric: true).Any(), hasSizes = CachePoints(sizeSource, numeric: true).Any();
                    x = Array.Empty<double>();
                    sizes = Array.Empty<double>();
                    if (hasX && !TryReadCachedBubbleNumbers(xSource, double.NaN, maximumPoints, out x) ||
                        hasSizes && !TryReadCachedBubbleNumbers(sizeSource, 0D, maximumPoints, out sizes)) return null;
                    cachedPoints = y.Count;
                    y = SourceVisibility.Select(visibility, ySource, y);
                    if (hasX) {
                        x = SourceVisibility.Select(visibility, xSource, x);
                    } else {
                        // Without numbers the points are counted; their names only appear in the legend.
                        x = Enumerable.Range(1, y.Count).Select(position => (double)position).ToArray();
                        names = SourceVisibility.Select(visibility, xSource, OfficeOpenXmlChartCacheReader.ReadCachedStrings(xSource, maximumPoints));
                    }
                    sizes = hasSizes ? SourceVisibility.Select(visibility, sizeSource, sizes) : new double[y.Count];
                    // The shortest list ends the series; sizes past it still count for the largest bubble.
                    int count = Math.Min(y.Count, Math.Min(x.Count, sizes.Count));
                    if (x.Count != count) x = x.Take(count).ToArray();
                    if (y.Count != count) y = y.Take(count).ToArray();
                }
                if (x.Count == 0) continue;
                projectionBudget.Reserve(x.Count);
                categories ??= x.Select((value, point) => names != null && point < names.Count ? names[point] :
                    double.IsNaN(value) ? string.Empty : value.ToString(CultureInfo.InvariantCulture)).ToArray();
                var text = element.Child(NsC, "tx");
                string name = text.ChildText(NsC, "v") ??
                    OfficeOpenXmlChartCacheReader.ReadCachedStrings(text, maximumPoints).FirstOrDefault() ??
                    string.Concat(text.ContentDescendants(NsA, "t").Select(value => value.InnerText));
                if (string.IsNullOrWhiteSpace(name)) {
                    if (!forDataUpdate && !text.Child(NsC, "strRef").IsNone) return null;
                    name = "Series " + (index + 1).ToString(CultureInfo.InvariantCulture);
                }
                var properties = element.Child(NsC, "spPr");
                var outline = properties.Child(NsA, "ln");
                var fill = OfficeOpenXmlThemeColorResolver.ResolveColor(properties.Child(NsA, "solidFill"), colorScheme);
                var stroke = OfficeOpenXmlThemeColorResolver.ResolveColor(outline.Child(NsA, "solidFill"), colorScheme);
                OfficeLength? width = outline.IntAttr("w") is int emus && emus > 0 ? OfficeLength.Emus(emus) : null;
                bool automaticColor = OfficeOpenXmlChartAutomaticColors.HasAutomaticSeriesColor(element);
                if (!forDataUpdate && fill == null) {
                    // Office colours bubbles without a stored fill from the chart style and theme.
                    fill = OfficeOpenXmlChartAutomaticColors.ResolveSeries(element, colorScheme,
                        projectionBudget.AutomaticColors);
                    if (fill == null) return null;
                    automaticColor = true;
                }
                // The formats of single points name their positions in the cache.
                IReadOnlyList<T>? Drawn<T>(IReadOnlyList<T>? formats) => formats == null ? null :
                    SourceVisibility.Select(visibility, ySource, formats).Take(x.Count).ToArray();
                var data = (OfficeSeries.CreateStoredBubble(name, x, y, sizes, fill,
                    Drawn(ReadBubblePointColors(element, cachedPoints, colorScheme, maximumPointOverrides)), markerOutlineColor: stroke,
                    markerOutlineWidth: width, showMarkerOutline: forDataUpdate ? outline.Child(NsA, "noFill").IsNone : stroke.HasValue) with { SeriesStyle = OfficeOpenXmlChartPointStyles.ReadSeriesStyle(element, colorScheme) }) with { PointStyles = forDataUpdate ? null : Drawn(OfficeOpenXmlChartPointStyles.Read(
                        OfficeOpenXmlChartPointStyles.GetBoundedPoints(element, maximumPointOverrides), cachedPoints, colorScheme)) };
                if (!forDataUpdate)
                    data = data.WithLineDetails(OfficeOpenXmlChartPlotDetails.ReadLineDetails(element, SourceVisibility.Formats(visibility))).WithErrorBars(OfficeOpenXmlChartErrorBars.Read(element, colorScheme, maximumPoints,
                        visibility == null ? null : (source, amounts) => SourceVisibility.Select(visibility, source, amounts)));
                series.Add(new Series(element.Child(NsC, "idx").UIntVal() ?? (uint)index,
                    data, hasAutomaticColor: automaticColor));
            }
            return categories == null || series.Count == 0 ? null : new Result(categories, series);
        }

        private static bool HasUnsupportedEffects(OfficeXmlNode properties, OfficeXmlNode scheme) =>
            properties.Child(NsA, "effectDag").HasChildElements() ||
            properties.Children().ToList().Any(child => (child.IsDrawing("effectLst") || child.IsDrawing("scene3d") || child.IsDrawing("sp3d")) &&
                !OfficeOpenXmlChartPointStyles.IsSupportedEffect(child, scheme));

        private static bool HasUnsupportedSeriesStyle(
            OfficeXmlNode properties, OfficeXmlNode scheme) =>
            HasUnsupportedPointStyle(properties, scheme);

        private static bool HasUnsupportedPointStyle(
            OfficeXmlNode properties, OfficeXmlNode scheme) =>
            properties.Children().ToList().Any(child => child.NamespaceId == NsA && child.LocalName is "gradFill" or "blipFill" or "grpFill") ||
            (properties.Child(NsA, "pattFill") is { IsNone: false } pattern &&
                !OfficeOpenXmlChartPointStyles.ReadHatch(pattern.Attribute("prst")).HasValue) ||
            HasUnsupportedEffects(properties, scheme) ||
            HasUnsupportedOutlineFill(properties.Child(NsA, "ln"));

        private static bool HasUnsupportedOutlineFill(OfficeXmlNode outline) =>
            !outline.IsNone &&
            (outline.IntAttr("w") == 0 && outline.Child(NsA, "noFill").IsNone ||
             outline.Attribute("algn") is string alignment &&
             alignment != "ctr" ||
             outline.Attribute("cmpd") is string compoundLine &&
             compoundLine != "sng" ||
             outline.Child(NsA, "miter") is { IsNone: false } miter && (miter.HasAttributes || miter.HasChildElements()) ||
             outline.Children().ToList().Any(child =>
                 !(child.NamespaceId == NsA && child.LocalName is "solidFill" or "noFill" or "round" or "bevel" or "miter")));

        private static bool HasUnresolvedSeriesColor(
            OfficeXmlNode properties, OfficeXmlNode colorScheme) {
            if (properties.Child(NsA, "pattFill") is { IsNone: false } pattern)
                return !OfficeOpenXmlChartPointStyles.IsSupportedPattern(pattern, colorScheme) ||
                    HasUnresolvedPointColor(properties, colorScheme);
            // An automatic fill comes from the chart style, which gives bubbles no outline. Other stored paints are not read.
            foreach (OfficeXmlNode paint in new[] { properties, properties.Child(NsA, "ln") })
                if (!paint.Child(NsA, "gradFill").IsNone || !paint.Child(NsA, "pattFill").IsNone || !paint.Child(NsA, "blipFill").IsNone) return true;
            return HasUnresolvedSolidFill(properties.Child(NsA, "solidFill"), colorScheme) ||
                HasUnresolvedSolidFill(properties.Child(NsA, "ln").Child(NsA, "solidFill"), colorScheme);
        }

        private static bool HasUnresolvedPointColor(
            OfficeXmlNode properties, OfficeXmlNode colorScheme) {
            if (HasUnresolvedSolidFill(properties.Child(NsA, "solidFill"), colorScheme) ||
                HasUnresolvedSolidFill(properties.Child(NsA, "ln").Child(NsA, "solidFill"), colorScheme)) return true;
            if (properties.Child(NsA, "pattFill") is { IsNone: false } pattern)
                return OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(pattern.Child(NsA, "fgClr")) ||
                    OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(pattern.Child(NsA, "bgClr")) ||
                    !OfficeOpenXmlThemeColorResolver.ResolveColor(pattern.Child(NsA, "fgClr"), colorScheme).HasValue ||
                    !OfficeOpenXmlThemeColorResolver.ResolveColor(pattern.Child(NsA, "bgClr"), colorScheme).HasValue;
            return false;
        }

        private static bool HasUnresolvedSolidFill(
            OfficeXmlNode fill, OfficeXmlNode colorScheme) =>
            !fill.IsNone &&
            (OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(fill) ||
             !OfficeOpenXmlThemeColorResolver.ResolveColor(fill, colorScheme).HasValue);

        private static IReadOnlyList<OfficeColor?>? ReadBubblePointColors(
            OfficeXmlNode series, int pointCount, OfficeXmlNode colorScheme, int maximumPointOverrides) {
            var colors = new OfficeColor?[pointCount];
            bool found = false;
            foreach (OfficeXmlNode point in OfficeOpenXmlChartPointStyles.GetBoundedPoints(series, maximumPointOverrides)) {
                uint? sourceIndex = point.Child(NsC, "idx").UIntVal();
                if (!sourceIndex.HasValue || sourceIndex.Value >= (uint)pointCount) continue;
                OfficeXmlNode properties =
                    point.Child(NsC, "spPr");
                OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveColor(
                    properties.Child(NsA, "solidFill"), colorScheme);
                if (!color.HasValue) continue;
                colors[(int)sourceIndex.Value] = color;
                found = true;
            }
            return found ? colors : null;
        }

        // Reads the cached numbers of a bubble series, with the given value in place of missing ones, or none when they may not be missing.
        private static bool TryReadCachedBubbleNumbers(OfficeXmlNode container,
            double? missing, int maximumPoints, out IReadOnlyList<double> values) {
            values = Array.Empty<double>();
            if (container.IsNone) {
                return false;
            }

            List<OfficeXmlNode> points =
                OfficeOpenXmlChartCacheReader.GetBoundedCachedPoints(CachePoints(container, numeric: true), maximumPoints);
            if (points.Count == 0) {
                return false;
            }

            int length = OfficeOpenXmlChartCacheReader.GetCachedPointLength(container, points,
                point => point.UIntAttr("idx"), maximumPoints);
            if (length != points.Count && !missing.HasValue) {
                return false;
            }

            var parsed = new double[length];
            var seen = new bool[length];
            for (int pointIndex = 0; pointIndex < points.Count; pointIndex++) {
                OfficeXmlNode point = points[pointIndex];
                uint rawIndex = point.UIntAttr("idx") ?? (uint)pointIndex;
                if (rawIndex >= (uint)length || seen[(int)rawIndex]) {
                    return false;
                }

                string? text = point.ChildText(NsC, "v");
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ||
                    double.IsNaN(value) || double.IsInfinity(value)) {
                    return false;
                }

                parsed[(int)rawIndex] = value;
                seen[(int)rawIndex] = true;
            }

            for (int index = 0; index < length; index++) {
                if (seen[index]) continue;
                if (!missing.HasValue) return false;
                parsed[index] = missing.Value;
            }

            values = parsed;
            return true;
        }
    }
}
