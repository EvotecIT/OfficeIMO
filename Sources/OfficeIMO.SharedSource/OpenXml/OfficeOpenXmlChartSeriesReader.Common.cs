using static OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartTextReader;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal {
    // What reading labels and presentation share. The Excel reader links only this part and the labels.
    internal static partial class OfficeOpenXmlChartSeriesReader {
        /// <summary>The cached points a visible-cells-only chart plots, by data source (c:val, c:cat, c:xVal, c:yVal,
        /// c:bubbleSize, and the c:plus and c:minus amounts of custom error bars).</summary>
        internal sealed class SourceVisibility {
            private readonly Dictionary<OfficeXmlNode, int[]> _visible;

            internal SourceVisibility(Dictionary<OfficeXmlNode, int[]> visible) => _visible = visible;

            /// <summary>Keeps the cached points whose source cells are visible, closing the gaps as Office does.</summary>
            internal static IReadOnlyList<T> Select<T>(SourceVisibility? visibility, OfficeXmlNode source, IReadOnlyList<T> values) {
                if (visibility == null || source.IsNone || !visibility._visible.TryGetValue(source, out int[]? offsets)) return values;
                var visible = new List<T>(offsets.Length);
                foreach (int offset in offsets) {
                    if (offset < values.Count) visible.Add(values[offset]);
                }
                return visible;
            }

            /// <summary>The positions of a source's drawn points in its cache, or null when all of them are drawn.</summary>
            internal static int[]? VisibleOffsets(SourceVisibility? visibility, OfficeXmlNode source) =>
                visibility != null && !source.IsNone && visibility._visible.TryGetValue(source, out int[]? offsets) ? offsets : null;

            /// <summary>Reads the number formats of the visible points; null when nothing is hidden.</summary>
            internal static OfficeOpenXmlChartSourceFormats.CellReader? Formats(SourceVisibility? visibility) => visibility == null ? null
                : new OfficeOpenXmlChartSourceFormats.CellReader(
                    source => visibility._visible.TryGetValue(source, out int[]? offsets) ? OfficeOpenXmlChartSourceFormats.Read(source)?.Select(offsets) : null,
                    source => visibility._visible.TryGetValue(source, out int[]? offsets) && offsets.Length == 0);

            internal static bool Filters(SourceVisibility? visibility, OfficeXmlNode source) =>
                visibility != null && !source.IsNone && visibility._visible.ContainsKey(source);
        }

        /// <summary>
        /// The cached points below <paramref name="node"/> in document order: numeric points (<c>c:pt</c> of
        /// <c>c:numCache</c> and <c>c:numLit</c>) or string points (of <c>c:strCache</c>, <c>c:strLit</c> and <c>c:lvl</c>),
        /// in the schema positions of those caches. Points inside extension markup below the node are left out.
        /// </summary>
        private static IEnumerable<OfficeXmlNode> CachePoints(OfficeXmlNode node, bool numeric) {
            // Walked without recursion, so deeply nested markup under a cache can't exhaust the stack, and outside
            // extension markup, whose content is not read as chart markup.
            for (OfficeXmlNode current = node.FirstChild; !current.IsNone; current = current.NextContentInSubtree(node)) {
                if (current.IsChart("pt") && IsPointParent(current.Parent, numeric)) yield return current;
            }
        }

        private static bool IsPointParent(OfficeXmlNode node, bool numeric) =>
            node.NamespaceId == NsC && (numeric
                ? node.LocalName is "numCache" or "numLit"
                : node.LocalName is "strCache" or "strLit" or "lvl");

        // The chart groups whose c:ser follows the pie series schema.
        private static bool IsPieSeriesGroup(OfficeXmlNode group) =>
            group.NamespaceId == NsC && group.LocalName is "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart";

        private readonly struct Surface {
            internal Surface(OfficeColor? fill, OfficeColor? stroke, double? width, OfficeStrokeDashStyle? dash, bool noFill, bool noOutline) {
                Fill = fill; Stroke = stroke; Width = width; Dash = dash; NoFill = noFill; NoOutline = noOutline;
            }
            internal OfficeColor? Fill { get; }
            internal OfficeColor? Stroke { get; }
            internal double? Width { get; }
            internal OfficeStrokeDashStyle? Dash { get; }
            internal bool NoFill { get; }
            internal bool NoOutline { get; }
            internal OfficeChartPointStyle? Paint { get; init; }
        }

        private static Surface ReadSurface(OfficeXmlNode properties, OfficeXmlNode scheme, OfficeXmlNode colorMap, bool area = false) {
            if (properties.IsNone) return default;
            OfficeChartPointStyle? paint = area ? OfficeOpenXmlChartFills.ReadSurface(properties, scheme, colorMap) : null;
            // An empty effect list, as Office writes on most chart surfaces, draws nothing.
            if (properties.Children().ToList().Any(child => !child.IsDrawing("solidFill") && !child.IsDrawing("noFill") && !child.IsDrawing("ln") &&
                !(paint != null && (child.IsDrawing("gradFill") || child.IsDrawing("pattFill") || child.IsDrawing("blipFill"))) &&
                !(child.IsDrawing("effectLst") && !child.HasChildElements())))
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface has an unsupported fill or effect.",
                    "A chart surface fill or effect the renderer cannot draw is left out.");
            var outline = properties.Child(NsA, "ln");
            // Office writes cap="flat" cmpd="sng" algn="ctr" and a round join on every chart surface.
            // Those defaults draw exactly; caps and joins only touch frame corners and axis-line ends,
            // which stay within a fraction of the hairline width at chart scale.
            if (outline.Attribute("cmpd") is string compound && compound != "sng")
                OfficeOpenXmlChartFidelityScope.Approximate("The chart outline attributes cannot be projected.",
                    "A compound chart outline is drawn as a single line.");
            if (outline.Attribute("algn") is string alignment && alignment != "ctr")
                OfficeOpenXmlChartFidelityScope.Approximate("The chart outline attributes cannot be projected.",
                    "An inset chart outline is drawn centred on its edge.");
            if (outline.Children().ToList().Any(child => !child.IsDrawing("solidFill") && !child.IsDrawing("noFill") && !child.IsDrawing("prstDash") &&
                    !child.IsDrawing("round") && !child.IsDrawing("bevel") && !(child.IsDrawing("miter") && !child.HasChildElements())))
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface has an unsupported outline.",
                    "A chart outline fill or line end the renderer cannot draw is drawn as a plain line.");
            if (OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(properties.Child(NsA, "solidFill")) ||
                OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(outline.Child(NsA, "solidFill")))
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface has an unsupported colour transform.",
                    "A chart surface colour transform the renderer cannot apply is ignored.");
            OfficeColor? fill = OfficeOpenXmlThemeColorResolver.ResolveColor(properties.Child(NsA, "solidFill"), scheme, colorMap: colorMap);
            OfficeColor? stroke = OfficeOpenXmlThemeColorResolver.ResolveColor(outline.Child(NsA, "solidFill"), scheme, colorMap: colorMap);
            if (!properties.Child(NsA, "solidFill").IsNone && !fill.HasValue || !outline.Child(NsA, "solidFill").IsNone && !stroke.HasValue)
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface colour cannot be resolved.",
                    "A chart surface colour that cannot be resolved is drawn with the default chart colour.");
            if (!outline.IsNone && outline.Child(NsA, "noFill").IsNone && !stroke.HasValue)
                OfficeOpenXmlChartFidelityScope.Approximate("The chart surface outline colour cannot be projected.",
                    "A chart surface outline colour that cannot be resolved is drawn with the default chart colour.");
            double? width = outline.IntAttr("w") is int emus ? emus / 12700d : null;
            if (width.HasValue && (width < 0 || width > OfficeChartStyleBounds.MaximumLineWidthPoints))
                throw new NotSupportedException("The chart outline width is outside the supported range.");
            if (width == 0) {
                width = outline.Child(NsA, "noFill").IsNone
                    ? OfficeChartStyleBounds.HairlineWidthPoints
                    : null;
            }
            var dash = ReadDash(outline);
            if (!outline.Child(NsA, "prstDash").IsNone && !dash.HasValue)
                throw new NotSupportedException("The chart outline dash pattern cannot be projected.");
            return new Surface(fill, stroke, width, dash, !properties.Child(NsA, "noFill").IsNone, !outline.Child(NsA, "noFill").IsNone) { Paint = paint };
        }

        /// <summary>
        /// Gives the secondary value axis of a layout its own line, text and gridlines. When one of the two value axes is
        /// deleted, both take the bounds and logarithmic base of the other, as Office then draws all series against it. Each keeps its own direction and display units. A tolerant caller also draws an
        /// axis that cannot be read like the primary one, with a notice, in a strict projection.
        /// </summary>
        internal static OfficeChartLayout WithSecondaryAxisLook(this OfficeChartLayout layout, OfficeXmlNode plot, OfficeXmlNode scheme, bool tolerant = false) {
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            try {
                return ReadSecondaryAxisLook(layout, plot, scheme, plain: false);
            } catch (NotSupportedException exception) when (tolerant || OfficeOpenXmlChartFidelityScope.AllowsApproximation) {
                OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
                // Without a primary axis there is no look to follow, and its series still need the scale of this one.
                OfficeOpenXmlChartFidelityScope.Record("The secondary value axis is drawn " + (layout.ShowValueAxis ? "like the primary one: " : "with its automatic look: ") + exception.Message);
                return layout.ShowValueAxis ? layout : ReadSecondaryAxisLook(layout, plot, scheme, plain: true);
            }
        }

        /// <summary>
        /// Gives the labels of the primary value axis their own text when it differs from that of the category axis. A tolerant
        /// caller draws text that cannot be read like that of the category axis.
        /// </summary>
        internal static OfficeChartLayout WithValueAxisText(this OfficeChartLayout layout, OfficeXmlNode plot, OfficeXmlNode scheme, bool tolerant = false) {
            OfficeXmlNode axis = OfficeOpenXmlChartSecondaryAxis.ResolveOwnText(plot);
            if (axis.IsNone) return layout;
            OfficeXmlNode chart = plot.Parent;
            NativeText text, category;
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            try {
                text = ReadTextOrApproximate(() => ReadNativeText(chart, axis, scheme), "value axis label");
            } catch (NotSupportedException exception) when (tolerant) {
                OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
                OfficeOpenXmlChartFidelityScope.Record("The value axis labels are drawn like those of the category axis: " + exception.Message);
                return layout;
            }
            try {
                category = ReadNativeText(chart, OfficeOpenXmlChartSecondaryAxis.ResolvePrimary(plot).Category, scheme);
            } catch (NotSupportedException) {
                // Its labels are drawn with the default formatting.
                category = default;
            }
            if (text.SameAs(category)) return layout;
            IOfficeChartPart? part = ChartPartOf(chart);
            OfficeXmlNode colorMap = part == null ? default : OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(part);
            bool horizontal = plot.Children(NsC, "barChart").ToList().Concat(plot.Children(NsC, "bar3DChart").ToList()).Any(bar => bar.ChildVal(NsC, "barDir") == "bar");
            // Without a font of its own the axis follows the theme, not the category axis.
            string? family = text.Family ?? (category.Family == null ? null : SchemeTypeface(scheme.Parent.Child(NsA, "fontScheme"), "minorFont"));
            return layout with {
                ValueAxisText = new OfficeChartAxisText(horizontal, text.Color ?? OfficeOpenXmlChartAutomaticFrame.Read(chart.Parent, scheme, colorMap).Text,
                    OfficeLength.Points(text.Size ?? OfficeOpenXmlChartAutomaticFrame.TextSize), family, text.Style)
            };
        }

        /// <summary>
        /// Gives a layout the units shown beside its value axes. Text formatting that cannot be drawn is reported and replaced
        /// by the automatic one, which is the bold text of the chart, as the unit alone is no reason to leave a chart out.
        /// </summary>
        internal static OfficeChartLayout WithUnits(this OfficeChartLayout layout, OfficeXmlNode plot, OfficeXmlNode scheme) {
            if (layout.SecondaryValueAxis is { } secondary && ReadUnit(plot, OfficeOpenXmlChartSecondaryAxis.Resolve(plot), scheme) is { } unit)
                layout = layout with { SecondaryValueAxis = secondary.WithUnit(unit) };
            return OfficeOpenXmlChartPlotSemantics.TryGetPhysicalAxes(plot, out OfficeXmlNode horizontal, out OfficeXmlNode vertical)
                ? layout with { HorizontalUnit = ReadUnit(plot, horizontal, scheme), VerticalUnit = ReadUnit(plot, vertical, scheme) } : layout;
        }

        private static OfficeChartUnitLabel? ReadUnit(OfficeXmlNode plot, OfficeXmlNode axis, OfficeXmlNode scheme) {
            if (!axis.IsChart("valAx") || OfficeOpenXmlChartPlotSemantics.ReadDisplayUnits(axis).Label is not string text) return null;
            OfficeXmlNode chart = plot.Parent, label = axis.Child(NsC, "dispUnits").Child(NsC, "dispUnitsLbl");
            NativeText format;
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            try {
                format = ReadTitleText(chart, label, scheme, allowMultiline: true);
            } catch (NotSupportedException exception) {
                OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
                OfficeOpenXmlChartFidelityScope.Record("The unit of a value axis is drawn with the automatic text format: " + exception.Message);
                format = ReadAutomaticUnitText(chart, scheme);
            }
            if (label.Child(NsC, "layout").Child(NsC, "manualLayout").Children().ToList().Count > 0)
                OfficeOpenXmlChartFidelityScope.Record("A unit of a value axis that was moved is drawn in its automatic position.");
            OfficeXmlNode shape = label.Child(NsC, "spPr");
            if (shape.Children().ToList().Concat(shape.Child(NsA, "ln").Children().ToList()).Any(paint => paint.IsDrawing("solidFill") || paint.IsDrawing("gradFill") ||
                    paint.IsDrawing("pattFill") || paint.IsDrawing("blipFill")))
                OfficeOpenXmlChartFidelityScope.Record("The fill and outline of the unit of a value axis are left out.");
            OfficeXmlNode body = label.Child(NsC, "txPr").Child(NsA, "bodyPr");
            OfficeXmlNode typed = label.Child(NsC, "tx").Child(NsC, "rich").Child(NsA, "bodyPr");
            if (!typed.IsNone) body = typed;
            return new OfficeChartUnitLabel(text, format.Color ?? OfficeColor.Black, format.Size ?? OfficeOpenXmlChartAutomaticFrame.TextSize, format.Family,
                format.Style ?? OfficeFontStyle.Bold, ReadTurn(body));
        }

        /// <summary>The bold text of the chart, or the automatic one if that cannot be drawn either.</summary>
        private static NativeText ReadAutomaticUnitText(OfficeXmlNode chart, OfficeXmlNode scheme) {
            IOfficeChartPart? part = ChartPartOf(chart);
            OfficeXmlNode colorMap = part == null ? default : OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(part);
            var automatic = new NativeText(OfficeOpenXmlChartAutomaticFrame.TextSize, OfficeFontStyle.Bold,
                OfficeOpenXmlChartAutomaticFrame.Read(chart.Parent, scheme, colorMap).Text, null);
            try {
                return ReadTextPropertyDefaults(automatic, chart.Parent.Child(NsC, "txPr"), scheme, colorMap);
            } catch (NotSupportedException) {
                return automatic;
            }
        }

        // Quarter turns are drawn; others are brought to the closest one.
        private static int? ReadTurn(OfficeXmlNode body) {
            int turned = body.Attribute("vert") switch { "vert" => 90, "vert270" => -90, _ => 0 };
            // -60000000 stands for the automatic direction.
            if (body.IntAttr("rot") is not int rotation || rotation == -60_000_000) return turned == 0 ? null : turned;
            double degrees = Math.IEEERemainder(rotation / 60_000D + turned, 360D);
            int quarter = degrees < -45D ? -90 : degrees > 45D ? 90 : 0;
            if (Math.Abs(degrees - quarter) > 0.5D) OfficeOpenXmlChartFidelityScope.Record("The unit of a value axis is turned by a quarter or not at all.");
            return quarter;
        }

        private static OfficeChartLayout ReadSecondaryAxisLook(OfficeChartLayout layout, OfficeXmlNode plot, OfficeXmlNode scheme, bool plain) {
            OfficeXmlNode axis = OfficeOpenXmlChartSecondaryAxis.Resolve(plot);
            if (layout.SecondaryValueAxis is not { } secondary || axis.IsNone) return layout;
            OfficeXmlNode chart = plot.Parent;
            IOfficeChartPart? part = ChartPartOf(chart);
            OfficeXmlNode colorMap = part == null ? default : OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(part);
            OfficeOpenXmlChartAutomaticFrame automatic = OfficeOpenXmlChartAutomaticFrame.Read(chart.Parent, scheme, colorMap);
            // Nothing of a deleted axis is seen, so what its look stores does not matter.
            bool deleted = OfficeOpenXmlChartSecondaryAxis.IsDeleted(axis);
            plain |= deleted;
            NativeText text = plain ? default : ReadTextOrApproximate(() => ReadNativeText(chart, axis, scheme), "secondary axis label");
            OfficeChartAxisLine Read(OfficeXmlNode properties, OfficeColor color) {
                Surface surface = plain ? default : ReadSurface(properties, scheme, colorMap);
                return new OfficeChartAxisLine(surface.NoOutline ? OfficeColor.Transparent : surface.Stroke ?? color,
                    surface.Width ?? OfficeOpenXmlChartAutomaticFrame.LineWidth, surface.Dash ?? OfficeStrokeDashStyle.Solid);
            }
            OfficeXmlNode major = axis.Child(NsC, "majorGridlines"), minor = axis.Child(NsC, "minorGridlines");
            OfficeChartValueAxisLayout own = secondary.WithLook(new OfficeChartSecondaryAxisLook(Read(axis.Child(NsC, "spPr"), automatic.Line),
                text.Color ?? automatic.Text, text.Size ?? OfficeOpenXmlChartAutomaticFrame.TextSize, text.Family, text.Style) {
                Deleted = deleted,
                Bars = OfficeOpenXmlChartCategoryGeometry.ReadBars(plot, OfficeChartAxisGroup.Secondary),
                Labels = axis.ChildVal(NsC, "tickLblPos") switch {
                    "none" => OfficeChartAxisTickLabelPosition.None,
                    "low" => OfficeChartAxisTickLabelPosition.Low,
                    "high" => OfficeChartAxisTickLabelPosition.High,
                    _ => OfficeChartAxisTickLabelPosition.NextTo
                },
                MajorGridlines = major.IsNone ? null : Read(major.Child(NsC, "spPr"), automatic.Line),
                MinorGridlines = minor.IsNone ? null : Read(minor.Child(NsC, "spPr"), automatic.MinorGridline)
            });
            bool bars = plot.Children(NsC, "barChart").ToList().Any(bar => bar.ChildVal(NsC, "barDir") == "bar");
            if (deleted) {
                own = own.WithLogarithmicScale(OfficeOpenXmlChartPlotSemantics.ReadLogBase(OfficeOpenXmlChartSecondaryAxis.ResolveScale(plot, axis)));
                return layout with { SecondaryValueAxis = bars
                    ? own.WithPlottingScale(layout.HorizontalAxisMinimum, layout.HorizontalAxisMaximum, layout.HorizontalAxisMajorUnit, layout.HorizontalAxisMinorUnit)
                    : own.WithPlottingScale(layout.VerticalAxisMinimum, layout.VerticalAxisMaximum, layout.VerticalAxisMajorUnit, layout.VerticalAxisMinorUnit) };
            }
            layout = layout with { SecondaryValueAxis = own };
            if (layout.ShowValueAxis) return layout;
            return bars
                ? layout with { HorizontalAxisMinimum = own.Minimum, HorizontalAxisMaximum = own.Maximum, HorizontalAxisMajorUnit = own.MajorUnit, HorizontalAxisMinorUnit = own.MinorUnit }
                : layout with { VerticalAxisMinimum = own.Minimum, VerticalAxisMaximum = own.Maximum, VerticalAxisMajorUnit = own.MajorUnit, VerticalAxisMinorUnit = own.MinorUnit };
        }

        private static OfficeStrokeDashStyle? ReadDash(OfficeXmlNode outline) => OfficeOpenXmlChartTrendlines.ReadDash(outline);

        /// <summary>
        /// Reads chart text formatting. Strict projections reject text the renderer cannot reproduce; best-effort
        /// projections draw that text with the default formatting and report it.
        /// </summary>
        internal static NativeText ReadTextOrApproximate(Func<NativeText> read, string role) {
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            try {
                return read();
            } catch (NotSupportedException exception) when (OfficeOpenXmlChartFidelityScope.AllowsApproximation) {
                OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
                OfficeOpenXmlChartFidelityScope.Record("The " + role + " text is drawn with default formatting: " + exception.Message);
                return default;
            }
        }

        // Whether a bubble chart shows any label at all. Labels that are switched off need no formatting that can be drawn.
        private static bool HasEnabledBubbleDataLabels(OfficeXmlNode chart) =>
            chart.ContentDescendants(NsC, "showLegendKey").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showVal").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showCatName").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showSerName").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showPercent").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showBubbleSize").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "dLbl").Any(label => {
                OfficeXmlNode delete = label.Child(NsC, "delete");
                return !label.Child(NsC, "tx").IsNone &&
                    (delete.IsNone || delete.BoolVal() == false);
            });
    }
}
