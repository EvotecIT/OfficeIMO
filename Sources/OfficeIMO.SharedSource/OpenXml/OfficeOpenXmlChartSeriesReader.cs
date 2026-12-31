using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal {
    /// <summary>Reads cached series into the shared model without format-specific chart types.</summary>
    internal static partial class OfficeOpenXmlChartSeriesReader {
        internal sealed class Series {
            internal Series(uint sourceIndex, OfficeSeries data, string? unsupportedAppearance = null,
                uint? sourceOrder = null, bool hasAutomaticColor = false) {
                SourceIndex = sourceIndex; Data = data; UnsupportedAppearance = unsupportedAppearance;
                SourceOrder = sourceOrder; HasAutomaticColor = hasAutomaticColor;
            }
            internal uint SourceIndex { get; }
            internal uint? SourceOrder { get; }
            internal OfficeSeries Data { get; }
            /// <summary>Why the series appearance cannot be rendered faithfully, or null when it can.</summary>
            internal string? UnsupportedAppearance { get; }
            internal bool HasUnsupportedAppearance => UnsupportedAppearance != null;
            /// <summary>Whether the colour was resolved from the chart style and theme rather than stored.</summary>
            internal bool HasAutomaticColor { get; }
        }

        internal sealed class Result {
            internal Result(IReadOnlyList<string> categories, IReadOnlyList<Series> series) {
                Categories = categories; Series = series;
            }
            internal IReadOnlyList<string> Categories { get; }
            internal IReadOnlyList<Series> Series { get; }
            internal SourceVisibility? Visibility { get; init; }
            /// <summary>Whether no series has categories, so their names are only positions.</summary>
            internal bool GeneratedCategories { get; init; }
            internal OfficeOpenXmlChartSourceFormats.CellReader? VisibleFormats => SourceVisibility.Formats(Visibility);
            internal OfficeChartData ToData() => new OfficeChartData(Categories, Series.Select(item => item.Data));
        }

        internal static Result? ReadCategories(IEnumerable<OfficeXmlNode> source,
            OfficeChartType kind, OfficeXmlNode scheme, OfficeChartAxisGroup axisGroup, int maximumPoints,
            bool validatePlot = true, ProjectionBudget? projectionBudget = null, int maximumPointOverrides = 1_000_000,
            bool forDataUpdate = false, bool keepMissingValues = false, SourceVisibility? visibility = null, int plotLength = 0) {
            List<OfficeXmlNode> elements = OrderSeries(OfficeOpenXmlChartCacheReader.GetBoundedCachedPoints(source, maximumPoints));
            if (validatePlot) ValidateSeriesPlotBudget(elements.FirstOrDefault(), maximumPoints);
            projectionBudget ??= new ProjectionBudget(maximumPoints);
            // Office leaves an empty cell out of the cache; a renderer needs to know it is missing, not zero.
            double missing = keepMissingValues ? double.NaN : 0D;
            IReadOnlyList<string> categories = Array.Empty<string>();
            bool categoriesShortened = false, generated = false;
            var populated = new List<(OfficeXmlNode Element, IReadOnlyList<double> Values, int Position)>();
            int maximumLength = 0;
            for (int position = 0; position < elements.Count; position++) {
                OfficeXmlNode element = elements[position];
                // A series whose value cells are all hidden plots nothing and is left out.
                OfficeXmlNode valueSource = element.Child(NsC, "val");
                var values = SourceVisibility.Select(visibility, valueSource,
                    OfficeOpenXmlChartCacheReader.ReadCachedNumbers(valueSource, maximumPoints, missing));
                if (values.Count == 0) continue;
                populated.Add((element, values, position));
                OfficeXmlNode categorySource = element.Child(NsC, "cat");
                var labels = SourceVisibility.Select(visibility, categorySource,
                    OfficeOpenXmlChartCacheReader.ReadCachedStrings(categorySource, maximumPoints));
                // Office names the axis after the first series with names, also when a later one has more of them.
                if (forDataUpdate ? labels.Count > categories.Count : categories.Count == 0 && labels.Count > 0) {
                    categories = labels;
                    categoriesShortened = SourceVisibility.Filters(visibility, categorySource);
                } else if (categories.Count == 0 && SourceVisibility.Filters(visibility, categorySource)) {
                    // Every category cell is hidden: Office leaves the labels empty until a longer list is found.
                    categoriesShortened = true;
                }
                // The axis is as long as the longest list of values, and further names have no place on it.
                maximumLength = Math.Max(maximumLength, forDataUpdate ? Math.Max(values.Count, labels.Count) : values.Count);
            }
            if (maximumLength == 0) return null;
            maximumLength = Math.Max(maximumLength, plotLength);
            if (categories.Count > maximumLength) categories = categories.Take(maximumLength).ToArray();
            // A series shortened by hidden cells has no point past its end. Without missing values that position
            // would read as zero, so such a chart is left to a caller that keeps missing values.
            if (!keepMissingValues && populated.Any(item => item.Values.Count < maximumLength &&
                    SourceVisibility.Filters(visibility, item.Element.Child(NsC, "val")))) return null;
            if (categories.Count < maximumLength) {
                // A point without a category has no place on a date axis.
                categoriesShortened |= !forDataUpdate && OfficeOpenXmlChartCategoryDetails.HasDateAxis(elements[0].Parent.Parent, SourceVisibility.Formats(visibility));
                // Office labels the positions past a category range shortened by hidden cells with nothing.
                // It numbers the points of a chart without categories and leaves those past a shorter list empty.
                generated = categories.Count == 0 && !categoriesShortened;
                bool numbered = generated && !forDataUpdate;
                categories = Enumerable.Range(0, maximumLength).Select(index => index < categories.Count ? categories[index] :
                    numbered ? (index + 1).ToString(CultureInfo.InvariantCulture) :
                    categoriesShortened || !forDataUpdate ? string.Empty : "Category " + (index + 1).ToString(CultureInfo.InvariantCulture)).ToArray();
            }
            var series = new List<Series>();
            foreach (var item in populated) {
                projectionBudget.Reserve(categories.Count);
                double[] normalized = Enumerable.Repeat(missing, categories.Count).ToArray();
                for (int index = 0; index < item.Values.Count; index++) normalized[index] = item.Values[index];
                series.Add(ReadSeries(item.Element, normalized, null, kind, scheme, axisGroup, item.Position, maximumPoints,
                    maximumPointOverrides, forDataUpdate, projectionBudget.AutomaticColors, visibility,
                    storedPoints: item.Values.Count < normalized.Length ? item.Values.Count : null));
            }
            return series.Count == 0 ? null : new Result(categories, series) { GeneratedCategories = generated };
        }

        internal static Result? ReadScatter(IEnumerable<OfficeXmlNode> source, OfficeXmlNode scheme, int maximumPoints,
            bool validatePlot = true, ProjectionBudget? projectionBudget = null, int maximumPointOverrides = 1_000_000,
            bool forDataUpdate = false, bool keepMissingValues = false, SourceVisibility? visibility = null) {
            var series = new List<Series>();
            IReadOnlyList<string>? categories = null;
            int sourcePosition = -1;
            projectionBudget ??= new ProjectionBudget(maximumPoints);
            var elements = OrderSeries(OfficeOpenXmlChartCacheReader.GetBoundedCachedPoints(source, maximumPoints));
            if (validatePlot) ValidateSeriesPlotBudget(elements.FirstOrDefault(), maximumPoints);
            foreach (OfficeXmlNode element in elements) {
                sourcePosition++;
                OfficeXmlNode xSource = element.Child(NsC, "xVal");
                OfficeXmlNode ySource = element.Child(NsC, "yVal");
                var x = SourceVisibility.Select(visibility, xSource,
                    OfficeOpenXmlChartCacheReader.ReadCachedNumbers(xSource, maximumPoints));
                var y = SourceVisibility.Select(visibility, ySource,
                    OfficeOpenXmlChartCacheReader.ReadCachedNumbers(ySource, maximumPoints,
                        keepMissingValues ? double.NaN : 0D));
                // Points without numeric X values are counted.
                if (!forDataUpdate && (xSource.IsNone || xSource.Child(NsC, "strRef").Exists || xSource.Child(NsC, "strLit").Exists))
                    x = Enumerable.Range(1, y.Count).Select(position => (double)position).ToArray();
                int count = Math.Min(x.Count, y.Count);
                if (count == 0) continue;
                projectionBudget.Reserve(Math.Max(x.Count, y.Count));
                double[] alignedX = x.Take(count).ToArray();
                categories ??= alignedX.Select(value => value.ToString(CultureInfo.InvariantCulture)).ToArray();
                series.Add(ReadSeries(element, y.Take(count).ToArray(), alignedX, OfficeChartType.Scatter,
                    scheme, OfficeChartAxisGroup.Primary, sourcePosition, maximumPoints, maximumPointOverrides,
                    forDataUpdate, projectionBudget.AutomaticColors, visibility));
            }
            return categories == null || series.Count == 0 ? null : new Result(categories, series);
        }

        /// <summary>Bounds normalized positions retained by one complete chart projection.</summary>
        internal sealed class ProjectionBudget {
            private readonly int _maximumPoints;
            private long _positions;
            internal ProjectionBudget(int maximumPoints = OfficeOpenXmlChartWriter.MaximumSharedChartPoints) => _maximumPoints = maximumPoints;
            internal OfficeOpenXmlChartAutomaticColors.SeriesResolutionContext AutomaticColors { get; } = new();
            internal void Reserve(int positions) {
                _positions += positions;
                ValidateTotalPoints(_positions, _maximumPoints);
            }
        }

        // A caller that reads longer series than the shared limit gets four times its own limit for the whole chart.
        private static long TotalPointLimit(int maximumPoints) => maximumPoints > OfficeOpenXmlChartWriter.MaximumSharedChartPoints
            ? 4L * maximumPoints : OfficeOpenXmlChartWriter.MaximumSharedChartPoints;

        private static void ValidateTotalPoints(long total, int maximumPoints) {
            if (total > TotalPointLimit(maximumPoints))
                throw new InvalidDataException("The chart series exceed the supported aggregate point limit.");
        }

        private static void ValidateSeriesPlotBudget(OfficeXmlNode series, int maximumPoints) {
            OfficeXmlNode plot = series.Parent.Parent;
            if (!plot.IsChart("plotArea")) return;
            ValidatePlotBudget(plot, maximumPoints);
        }

        internal static void ValidatePlotBudget(OfficeXmlNode plot, int maximumPoints) {
            long total = 0, stored = 0;
            foreach (OfficeXmlNode layer in plot.Children()) {
                foreach (OfficeXmlNode item in layer.Children()) {
                    if (item.LocalName != "ser") continue;
                    int length = 0, storedLength = 0;
                    foreach (OfficeXmlNode cache in item.Children()) {
                        if (cache.NamespaceId != NsC || cache.LocalName is not ("val" or "xVal" or "yVal" or "bubbleSize" or "cat")) continue;
                        var points = OfficeOpenXmlChartCacheReader.GetBoundedCachedPoints(CachePoints(cache, numeric: true), maximumPoints);
                        if (points.Count == 0) points = OfficeOpenXmlChartCacheReader.GetBoundedCachedPoints(CachePoints(cache, numeric: false), maximumPoints);
                        length = Math.Max(length, OfficeOpenXmlChartCacheReader.GetCachedPointLength(cache, points, point => point.UIntAttr("idx"), maximumPoints));
                        storedLength = Math.Max(storedLength, points.Count);
                    }
                    total += length;
                    stored += storedLength;
                    ValidateTotalPoints(total, maximumPoints);
                    if (total > OfficeOpenXmlChartWriter.MaximumSharedChartPoints && OfficeOpenXmlChartCacheReader.IsMostlyEmpty(total, stored))
                        throw new InvalidDataException("The chart series declare far more points than they store.");
                }
            }
        }

        private static Series ReadSeries(OfficeXmlNode element, IReadOnlyList<double> values,
            IReadOnlyList<double>? xValues, OfficeChartType kind, OfficeXmlNode scheme,
            OfficeChartAxisGroup axisGroup, int fallbackIndex, int maximumPoints, int maximumPointOverrides,
            bool forDataUpdate, OfficeOpenXmlChartAutomaticColors.SeriesResolutionContext colorContext,
            SourceVisibility? visibility = null, int? storedPoints = null) {
            OfficeXmlNode properties = element.Child(NsC, "spPr");
            OfficeXmlNode outline = properties.Child(NsA, "ln");
            OfficeColor? fill = OfficeOpenXmlThemeColorResolver.ResolveColor(properties.Child(NsA, "solidFill"), scheme);
            OfficeColor? stroke = OfficeOpenXmlThemeColorResolver.ResolveColor(outline.Child(NsA, "solidFill"), scheme);
            bool filled = kind == OfficeChartType.Pie || kind == OfficeChartType.Doughnut || kind == OfficeChartType.Bubble ||
                kind == OfficeChartType.Area || kind == OfficeChartType.AreaStacked || kind == OfficeChartType.AreaStacked100 ||
                kind == OfficeChartType.ColumnClustered || kind == OfficeChartType.ColumnStacked || kind == OfficeChartType.ColumnStacked100 ||
                kind == OfficeChartType.BarClustered || kind == OfficeChartType.BarStacked || kind == OfficeChartType.BarStacked100;
            double? width = outline.IntAttr("w") is int emus && emus > 0 ? emus / 12700d : null;
            if (width > OfficeChartStyleBounds.MaximumLineWidthPoints)
                throw new InvalidDataException("The native chart line width exceeds the supported DrawingML bound.");
            OfficeXmlNode marker = element.Child(NsC, "marker");
            OfficeXmlNode markerProperties = marker.Child(NsC, "spPr");
            OfficeColor? markerFill = OfficeOpenXmlThemeColorResolver.ResolveColor(markerProperties.Child(NsA, "solidFill"), scheme);
            double? markerSize = marker.Child(NsC, "size").ByteVal();
            if (markerSize.HasValue && (markerSize < 2 || markerSize > 72))
                throw new InvalidDataException("The native chart marker size is outside the supported DrawingML bound.");
            OfficeChartMarkerShape? markerShape = Enum.TryParse(marker.ChildVal(NsC, "symbol"),
                ignoreCase: true, out OfficeChartMarkerShape parsedShape) ? parsedShape : null;
            if (!markerSize.HasValue && markerShape.HasValue && markerShape != OfficeChartMarkerShape.None)
                markerSize = 5;
            OfficeXmlNode markerOutline = markerProperties.Child(NsA, "ln");
            OfficeColor? markerOutlineColor = OfficeOpenXmlThemeColorResolver.ResolveColor(markerOutline.Child(NsA, "solidFill"), scheme);
            double? markerOutlineWidth = markerOutline.IntAttr("w") is int markerEmus && markerEmus > 0 ? markerEmus / 12700d : null;
            if (markerOutlineWidth > OfficeChartStyleBounds.MaximumLineWidthPoints)
                throw new InvalidDataException("The native chart marker width exceeds the supported DrawingML bound.");
            OfficeXmlNode text = element.Child(NsC, "tx");
            string name = text.ChildText(NsC, "v") ?? string.Empty;
            if (string.IsNullOrWhiteSpace(name)) {
                var cache = OfficeOpenXmlChartCacheReader.ReadCachedStrings(text, maximumPoints);
                name = cache.FirstOrDefault() ?? string.Concat(text.ContentDescendants(NsA, "t").Select(item => item.InnerText));
            }
            if (string.IsNullOrWhiteSpace(name)) {
                if (!forDataUpdate && !text.Child(NsC, "strRef").IsNone)
                    throw new NotSupportedException("The formula-based chart series name has no cached value.");
                name = "Series " + (fallbackIndex + 1).ToString(CultureInfo.InvariantCulture);
            }
            OfficeColor?[]? pointColors = null;
            IReadOnlyList<OfficeXmlNode> pointOverrides = OfficeOpenXmlChartPointStyles.GetBoundedPoints(element, maximumPointOverrides);
            if (forDataUpdate) pointOverrides = Array.Empty<OfficeXmlNode>();
            // Points are formatted by their position in the cache; hidden ones are left out and the others move up.
            int[]? shown = SourceVisibility.VisibleOffsets(visibility, element.Child(NsC, xValues == null ? "val" : "yVal"));
            // A scatter series ends with its shorter list.
            if (shown?.Length > values.Count) shown = shown.Take(values.Count).ToArray();
            int cachedPoints = shown == null ? values.Count : shown.Length == 0 ? 0 : shown[shown.Length - 1] + 1;
            if (shown != null) pointOverrides = pointOverrides.Where(point =>
                point.Child(NsC, "idx").UIntVal() is not uint index || index <= int.MaxValue && Array.BinarySearch(shown, (int)index) >= 0).ToArray();
            T[]? Drawn<T>(IReadOnlyList<T>? formats) {
                if (formats == null || shown == null) return formats as T[] ?? formats?.ToArray();
                var drawn = new T[values.Count];
                for (int index = 0; index < drawn.Length && index < shown.Length; index++) drawn[index] = formats[shown[index]];
                return drawn;
            }
            foreach (OfficeXmlNode point in pointOverrides) {
                uint? index = point.Child(NsC, "idx").UIntVal();
                if (!index.HasValue || index.Value >= cachedPoints) continue;
                OfficeXmlNode pointFill = point.Child(NsC, "spPr").Child(NsA, "solidFill");
                OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveColor(pointFill, scheme);
                if (!pointFill.IsNone && !color.HasValue)
                    throw new NotSupportedException("The chart point fill cannot be resolved for a managed snapshot.");
                if (!color.HasValue) continue;
                pointColors ??= new OfficeColor?[cachedPoints];
                pointColors[(int)index.Value] = color;
            }
            pointColors = Drawn(pointColors);
            string? unsupported = null;
            void Reject(bool condition, string reason) {
                if (condition && unsupported == null) unsupported = reason;
            }
            OfficeXmlNode group = element.Parent;
            // Only line, scatter and marked radar groups give their series automatic markers. Office draws them on line
            // series without a stored marker even when the group's c:marker is 0, and whatever the scatter style says.
            bool inheritedMarkers = group.NamespaceId == NsC && group.LocalName switch {
                "lineChart" or "scatterChart" => true,
                "radarChart" => group.ChildVal(NsC, "radarStyle") == "marker",
                _ => false
            };
            bool flatThreeDimensional = group.LocalName.EndsWith("3DChart", StringComparison.Ordinal);
            // A 3-D line is a ribbon filled with the series colour; its flat projection is a
            // plain line in that colour without markers.
            bool ribbon = group.IsChart("line3DChart");
            if (ribbon) inheritedMarkers = false;
            bool showMarkers = markerShape.HasValue && markerShape != OfficeChartMarkerShape.Auto
                ? markerShape != OfficeChartMarkerShape.None : inheritedMarkers;
            if (ribbon && !forDataUpdate) showMarkers = false;
            bool connectLine = ribbon || outline.Child(NsA, "noFill").IsNone;
            if (ribbon) {
                stroke ??= fill;
                if (!outline.Child(NsA, "noFill").IsNone) outline = OfficeXmlNode.None;
            }
            // Series without a stored symbol use Office's automatic marker sequence.
            if (showMarkers && (!markerShape.HasValue || markerShape == OfficeChartMarkerShape.Auto) && !forDataUpdate) {
                markerShape = OfficeOpenXmlChartAutomaticColors.ResolveMarker(element.Child(NsC, "idx").UIntVal() ?? (uint)fallbackIndex);
                markerSize ??= OfficeOpenXmlChartAutomaticColors.DocumentMarkerScale * OfficeOpenXmlChartAutomaticColors.ResolveMarkerSize(
                    OfficeOpenXmlChartAutomaticColors.ReadStyle(element.Ancestor(NsC, "chartSpace")));
            }
            Reject(showMarkers && markerShape == OfficeChartMarkerShape.Picture && !OfficeOpenXmlChartFills.IsSupported(markerProperties.Child(NsA, "blipFill"), scheme), "picture markers");
            Reject(connectLine && !outline.Child(NsA, "prstDash").IsNone && ReadDash(outline) == null,
                "a line dash pattern");
            bool area = kind == OfficeChartType.Area || kind == OfficeChartType.AreaStacked || kind == OfficeChartType.AreaStacked100;
            Reject(!IsSupportedSeriesShape(properties, scheme, filled, area, connectLine, flatThreeDimensional),
                "a series fill, line or effect");
            Reject(showMarkers && !IsSupportedSeriesShape(markerProperties, scheme, true),
                "a marker fill or effect");
            OfficeSeriesLineDetails? lineDetails = forDataUpdate ? null : OfficeOpenXmlChartPlotDetails.ReadLineDetails(element, SourceVisibility.Formats(visibility), scheme);
            bool ribbonHasFill = ribbon && properties.Child(NsA, "noFill").IsNone;
            OfficeColor? seriesColor = ribbon ? ribbonHasFill ? fill : stroke :
                filled ? fill : !connectLine && showMarkers ? markerFill ?? stroke ?? fill : stroke ?? fill;
            bool automaticColor = OfficeOpenXmlChartAutomaticColors.HasAutomaticSeriesColor(element);
            if (!forDataUpdate && seriesColor == null && kind is not OfficeChartType.Pie and not OfficeChartType.Doughnut) {
                // Office colours series without a stored colour from the chart style and theme.
                seriesColor = OfficeOpenXmlChartAutomaticColors.ResolveSeries(element, scheme, colorContext);
                Reject(seriesColor == null, "an automatic colour whose theme colours cannot be resolved");
                automaticColor = true;
            }
            if (!filled && showMarkers && markerFill.HasValue && markerFill != seriesColor) {
                // Keep native marker fill separate from the connecting stroke. Existing
                // point fills take precedence over the series marker's inherited fill.
                pointColors ??= new OfficeColor?[values.Count];
                for (int index = 0; index < pointColors.Length; index++) pointColors[index] ??= markerFill;
            }
            OfficeChartPointStyle? seriesPaint = OfficeOpenXmlChartPointStyles.ReadSeriesStyle(element, scheme);
            if (filled && (seriesPaint?.FillGradient != null || seriesPaint?.Fill is OfficeChartPathFill)) seriesColor = seriesPaint.FillColor;
            if (ribbon && !forDataUpdate) {
                // A 3-D ribbon projects its fill into a flat line. Its native edge's
                // no-fill controls the ribbon border, not visibility of that projection.
                var projection = OfficeOpenXmlChartPointStyles.ReadRibbonPaint(element, scheme, colorContext);
                seriesColor = projection.Color;
                seriesPaint = projection.Paint;
                automaticColor = projection.Automatic;
            }
            bool unsupportedPoints = pointOverrides.Any(point => point.Child(NsC, "idx").UIntVal() is uint index && index < cachedPoints &&
                (OfficeOpenXmlChartPointStyles.HasUnsupportedPointContent(point) || !point.Child(NsC, "spPr").IsNone &&
                    !OfficeOpenXmlChartPointStyles.IsSupported(point.Child(NsC, "spPr"), scheme, flatThreeDimensional)));
            Reject(unsupportedPoints, "data point formatting");
            // Unsupported appearance blocks static export, but update-only readers still need
            // the cached series. Native formatting remains in the source XML for the writer.
            IReadOnlyList<OfficeChartPointStyle?>? styles = unsupportedPoints ? null : Drawn(OfficeOpenXmlChartPointStyles.Read(pointOverrides, cachedPoints, scheme, flatThreeDimensional));
            if (!forDataUpdate) {
                styles = OfficeOpenXmlChartPlotDetails.ApplyNegativeFill(element, values, styles, scheme, name, shown);
                styles = OfficeOpenXmlChartPlotDetails.ApplySliceOutlines(element, values.Count, styles, scheme);
                seriesPaint = OfficeChartPointStyle.Inherit(seriesPaint, OfficeOpenXmlChartPlotDetails.ReadAutomaticOutline(element, scheme, seriesColor));
            }
            var data = new OfficeSeries(name, values) {
                XValues = xValues,
                StoredPoints = storedPoints,
                Color = seriesColor,
                PointColors = pointColors,
                ShowMarkers = showMarkers,
                ConnectLine = connectLine,
                MarkerSize = markerSize.HasValue ? OfficeLength.Points(markerSize.Value) : (OfficeLength?)null,
                MarkerShape = markerShape,
                MarkerOutlineColor = markerOutlineColor,
                MarkerOutlineWidth = markerOutlineWidth.HasValue ? OfficeLength.Points(markerOutlineWidth.Value) : (OfficeLength?)null,
                StrokeWidth = width.HasValue ? OfficeLength.Points(width.Value) : (OfficeLength?)null,
                StrokeDashStyle = ReadDash(outline),
                ChartType = kind,
                AxisGroup = axisGroup,
                SeriesStyle = seriesPaint,
                PointStyles = styles
            };
            if (!forDataUpdate) {
                data = (data with { Trendline = OfficeOpenXmlChartTrendlines.Read(element, scheme, name) })
                    .WithErrorBars(OfficeOpenXmlChartErrorBars.Read(element, scheme, maximumPoints,
                        visibility == null ? null : (source, amounts) => SourceVisibility.Select(visibility, source, amounts)))
                    .WithLineDetails(lineDetails);
            }
            if (kind is OfficeChartType.Pie or OfficeChartType.Doughnut) {
                if (OfficeOpenXmlChartExplosions.TryRead(element, pointOverrides, cachedPoints,
                    out int[]? explosions))
                    data = data with { PointExplosions = Drawn(explosions) };
                else Reject(true, "slice explosions");
            }
            return new Series(element.Child(NsC, "idx").UIntVal() ?? (uint)fallbackIndex, data,
                unsupported == null ? null : "The chart series '" + name + "' uses " + unsupported + " that the shared chart renderer cannot draw.",
                element.Child(NsC, "order").UIntVal(), automaticColor);
        }

    }
}
