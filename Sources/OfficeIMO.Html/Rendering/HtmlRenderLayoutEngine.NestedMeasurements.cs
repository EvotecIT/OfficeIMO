using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Flex and grid containers measure their items and then lay them out again at the allocated size.
    // Repeating both for every ancestor doubles the work at each nesting level, so the sizes measured
    // inside one outermost container are kept until that container is complete.
    private const int MaximumNestedMeasurements = 16_384;
    private readonly Dictionary<IElement, List<NestedMeasurement>> _nestedMeasurements = new();
    private int _nestedMeasurementCount;
    private int _formattingContainerDepth;
    private int _formattingContainerCount;

    private enum NestedMeasurementKind {
        ItemLayout,
        FlexAutoBasis,
        FlexAutomaticMinimum,
        FlexContentWidths,
        ColumnCrossBasis,
        GridContributions,
        TableOuterWidths,
        GridOuterWidths,
        ContentWidths
    }

    // Constrained page projection consumes its source while it lays out, so it always measures again.
    // Multi-column content does not: a column source is split only between blocks that are outside every flexbox,
    // grid and table, and the surrounding columns decide only where a finished box may break, not its size.
    private bool CanReuseNestedMeasurements => _constrainedSourceProjection == null;

    // Nested columns still get their own measurements, because the depth selects their break rules and diagnostics.
    private int ColumnMeasurementContext => (_columnContentDepth * 2 + (_columnBreakFallbackDepth > 0 ? 1 : 0)) << 8;

    private FormattingContainerScope EnterFormattingContainer() => new(this);

    /// <summary>
    /// Sizes an item whose container always lays it out again. The returned block of a repeated
    /// measurement carries only its size and must not be painted or paginated.
    /// </summary>
    private HtmlRenderFlowBlock MeasureFlexItem(FlexItem item, double containingWidth, HtmlRenderBoxStyle parentStyle,
        int depth, bool retainsPageBoundaries, out bool sizeOnly) {
        sizeOnly = false;
        if (item.Element == null || !CanReuseNestedMeasurements) return WithMeasuredMargins(LayoutFlexItem(item, containingWidth, parentStyle, depth, retainsPageBoundaries: retainsPageBoundaries));
        int context = (retainsPageBoundaries && _suppressedPageBoundaryDepth == 0 ? 1 : 0)
            | (_tablePageSourceDepth == _specializedPageSourceDepth ? 2 : 0)
            | ColumnMeasurementContext;
        if (TryGetNestedMeasurement(NestedMeasurementKind.ItemLayout, item.Element, containingWidth, item.Style, parentStyle,
            depth, context, out NestedMeasurement? known)) {
            CheckCancellation();
            ChargeLayoutOperation("repeated item measurement");
            sizeOnly = true;
            return new HtmlRenderFlowBlock(containingWidth, known!.First, Array.Empty<HtmlRenderVisual>(),
                HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, false, item.Source) {
                    UnfragmentedHeight = known.Unfragmented, MeasuredMargins = known.Second
                };
        }

        HtmlRenderBoxStyle style = item.Style.Clone();
        HtmlRenderBoxStyle parent = parentStyle.Clone();
        int containers = _formattingContainerCount;
        HtmlRenderFlowBlock block = WithMeasuredMargins(LayoutFlexItem(item, containingWidth, parentStyle, depth, retainsPageBoundaries: retainsPageBoundaries));
        // Items without a container of their own are measured once per enclosing measurement either way.
        if (_formattingContainerCount != containers)
            KeepNestedMeasurement(new NestedMeasurement(NestedMeasurementKind.ItemLayout, containingWidth, style, parent, depth, context,
                block.Height, block.MeasuredMargins, block.UnfragmentedHeight, _styleResolver.CaptureResolution()), item.Element);
        return block;
    }

    private static HtmlRenderFlowBlock WithMeasuredMargins(HtmlRenderFlowBlock block) {
        if (block.HasCollapsibleMargins) block.MeasuredMargins = block.CollapsibleMarginTop + block.CollapsibleMarginBottom;
        return block;
    }

    /// <summary>Resolves the intrinsic widths of one box, or returns those already resolved for the same box in this container.</summary>
    private (double Minimum, double Maximum) ResolveNestedWidths<TState>(NestedMeasurementKind kind, IElement? element, double availableWidth,
        HtmlRenderBoxStyle style, int depth, int context, TState state, Func<TState, (double Minimum, double Maximum)> resolve) {
        if (element?.FirstElementChild == null || !CanReuseNestedMeasurements) return resolve(state);
        using var container = EnterFormattingContainer();
        context |= ColumnMeasurementContext;
        if (TryGetNestedMeasurement(kind, element, availableWidth, style, null, depth, context, out NestedMeasurement? known)) {
            CheckCancellation();
            ChargeLayoutOperation("repeated intrinsic measurement");
            return (known!.First, known.Second);
        }
        HtmlRenderBoxStyle key = style.Clone();
        (double Minimum, double Maximum) widths = resolve(state);
        KeepNestedMeasurement(new NestedMeasurement(kind, availableWidth, key, null, depth, context,
            widths.Minimum, widths.Maximum, null, _styleResolver.CaptureResolution()), element);
        return widths;
    }

    private bool TryGetNestedMeasurement(NestedMeasurementKind kind, IElement element, double width, HtmlRenderBoxStyle style,
        HtmlRenderBoxStyle? parentStyle, int depth, int context, out NestedMeasurement? known) {
        known = null;
        if (!_nestedMeasurements.TryGetValue(element, out List<NestedMeasurement>? measurements)) return false;
        for (int index = measurements.Count - 1; index >= 0; index--) {
            NestedMeasurement candidate = measurements[index];
            // Intrinsic widths use the depth only for the nesting limit, which a deeper measurement already met.
            if (candidate.Kind != kind || (kind == NestedMeasurementKind.ItemLayout ? candidate.Depth != depth : candidate.Depth < depth)
                || candidate.Context != context || !candidate.Width.Equals(width)
                || !candidate.Style.HasSameValues(style)
                || (parentStyle == null ? candidate.ParentStyle != null : !parentStyle.HasSameValues(candidate.ParentStyle))
                || !_styleResolver.TryRestoreResolution(candidate.Resolution)) continue;
            known = candidate;
            return true;
        }
        return false;
    }

    private void KeepNestedMeasurement(NestedMeasurement measurement, IElement element) {
        if (_nestedMeasurementCount >= MaximumNestedMeasurements) ClearNestedMeasurements();
        if (!_nestedMeasurements.TryGetValue(element, out List<NestedMeasurement>? measurements))
            _nestedMeasurements[element] = measurements = new List<NestedMeasurement>(2);
        measurements.Add(measurement);
        _nestedMeasurementCount++;
    }

    private void ClearNestedMeasurements() {
        if (_nestedMeasurementCount == 0) return;
        _nestedMeasurements.Clear();
        _nestedMeasurementCount = 0;
    }

    private readonly struct FormattingContainerScope : IDisposable {
        private readonly HtmlRenderLayoutEngine _engine;

        internal FormattingContainerScope(HtmlRenderLayoutEngine engine) {
            _engine = engine;
            engine._formattingContainerDepth++;
            engine._formattingContainerCount = unchecked(engine._formattingContainerCount + 1);
        }

        public void Dispose() {
            if (--_engine._formattingContainerDepth == 0) _engine.ClearNestedMeasurements();
        }
    }

    private sealed class NestedMeasurement {
        internal NestedMeasurement(NestedMeasurementKind kind, double width, HtmlRenderBoxStyle style, HtmlRenderBoxStyle? parentStyle,
            int depth, int context, double first, double second, double? unfragmented, HtmlRenderStyleResolver.WidthIndependentResolution resolution) {
            Kind = kind;
            Width = width;
            Style = style;
            ParentStyle = parentStyle;
            Depth = depth;
            Context = context;
            First = first;
            Second = second;
            Unfragmented = unfragmented;
            Resolution = resolution;
        }

        internal NestedMeasurementKind Kind { get; }
        internal double Width { get; }
        internal HtmlRenderBoxStyle Style { get; }
        internal HtmlRenderBoxStyle? ParentStyle { get; }
        internal int Depth { get; }
        internal int Context { get; }
        internal double First { get; }
        internal double Second { get; }
        internal double? Unfragmented { get; }
        internal HtmlRenderStyleResolver.WidthIndependentResolution Resolution { get; }
    }
}
