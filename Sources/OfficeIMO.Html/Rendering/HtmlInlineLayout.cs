namespace OfficeIMO.Html;

internal sealed class HtmlInlineLayout {
    internal HtmlInlineLayout(
        IEnumerable<HtmlRenderVisual> visuals,
        double height,
        IEnumerable<double>? breakOffsets = null,
        IEnumerable<HtmlCssRunningStringAssignment>? runningStringAssignments = null,
        IEnumerable<HtmlInlineBreakProgress>? breakProgress = null,
        bool supportsContinuationReflow = false,
        double? normalFlowHeight = null,
        IEnumerable<double>? lineBreakOffsets = null,
        IEnumerable<HtmlFloatExclusion>? floatExclusions = null,
        HtmlRenderFlowBlock? interruptedFlow = null,
        IEnumerable<HtmlRenderForcedBreak>? forcedBreaks = null,
        IEnumerable<HtmlRenderLineBreakGroup>? lineBreakGroups = null,
        IEnumerable<HtmlRenderContinuationGroup>? continuationGroups = null,
        IEnumerable<HtmlRenderTrailingGroup>? trailingGroups = null,
        double? pagedPaintExtent = null,
        bool? hasInFlowLineBoxes = null,
        IEnumerable<HtmlRenderAvoidBreakRange>? avoidBreakRanges = null,
        IEnumerable<HtmlRenderBreakRange>? safeBreakRanges = null) {
        Visuals = visuals is IReadOnlyList<HtmlRenderVisual> list && list.Count == 0 ? Array.Empty<HtmlRenderVisual>() : visuals.ToArray();
        Height = height;
        NormalFlowHeight = normalFlowHeight ?? height;
        HasInFlowLineBoxes = hasInFlowLineBoxes;
        PagedPaintExtent = Math.Max(height, pagedPaintExtent ?? height);
        BreakOffsets = SnapshotOptionalMetadata(breakOffsets);
        SafeBreakRanges = HtmlRenderBreakRange.Normalize(safeBreakRanges ?? Array.Empty<HtmlRenderBreakRange>(), PagedPaintExtent);
        LineBreakOffsets = lineBreakOffsets == null || SameOffsets(lineBreakOffsets, BreakOffsets)
            ? BreakOffsets : SnapshotOptionalMetadata(lineBreakOffsets);
        RunningStringAssignments = SnapshotOptionalMetadata(runningStringAssignments);
        BreakProgress = SnapshotOptionalMetadata(breakProgress);
        ForcedBreaks = SnapshotOptionalMetadata(forcedBreaks);
        LineBreakGroups = SnapshotOptionalMetadata(lineBreakGroups);
        AvoidBreakRanges = SnapshotOptionalMetadata(avoidBreakRanges);
        ContinuationGroups = SnapshotOptionalMetadata(continuationGroups);
        TrailingGroups = SnapshotOptionalMetadata(trailingGroups);
        SupportsContinuationReflow = supportsContinuationReflow;
        InterruptedFlow = interruptedFlow;
        FloatExclusions = SnapshotOptionalMetadata(floatExclusions);
    }

    // Keep nonempty metadata detached; empty deferred sequences need no list or wrapper.
    private static IReadOnlyList<T> SnapshotOptionalMetadata<T>(IEnumerable<T>? source) {
        if (source == null || source is ICollection<T> { Count: 0 }) return Array.Empty<T>();
        return source.ToArray();
    }

    // Without floats every line end is also a page-break candidate, so both views can share one snapshot.
    private static bool SameOffsets(IEnumerable<double> offsets, IReadOnlyList<double> other) {
        if (offsets is not IReadOnlyList<double> list || list.Count != other.Count) return false;
        for (int index = 0; index < list.Count; index++) if (list[index] != other[index]) return false;
        return true;
    }

    internal IReadOnlyList<HtmlRenderVisual> Visuals { get; }
    internal double Height { get; }
    /// <summary>The width of the lines when a vertical table cell was laid out; its height is then the line length.</summary>
    internal double? VerticalContentWidth { get; init; }
    internal double NormalFlowHeight { get; }
    // Unknown on specialized layouts; ordinary line construction supplies the fact
    // before fragmentation filters or paint visibility can discard its evidence.
    internal bool? HasInFlowLineBoxes { get; }
    // Shared float contexts can paint beyond this chunk's normal-flow height.
    internal double PagedPaintExtent { get; }
    /// <summary>Page-break candidates; may exclude line ends inside a floated box.</summary>
    internal IReadOnlyList<double> BreakOffsets { get; }
    /// <summary>Closed source-coordinate intervals that can supply page-break candidates.</summary>
    internal IReadOnlyList<HtmlRenderBreakRange> SafeBreakRanges { get; }
    /// <summary>All line ends used to count widows and orphans, including lines beside floats.</summary>
    internal IReadOnlyList<double> LineBreakOffsets { get; }
    internal IReadOnlyList<HtmlCssRunningStringAssignment> RunningStringAssignments { get; }
    internal IReadOnlyList<HtmlInlineBreakProgress> BreakProgress { get; }
    internal bool SupportsContinuationReflow { get; }
    internal HtmlRenderFlowBlock? InterruptedFlow { get; }
    internal IReadOnlyList<HtmlFloatExclusion> FloatExclusions { get; }
    // Float fragmentation belongs to the inline chunk that paints the float.
    // Carry it once through wrappers instead of rediscovering shared placements.
    internal IReadOnlyList<HtmlRenderForcedBreak> ForcedBreaks { get; }
    internal IReadOnlyList<HtmlRenderLineBreakGroup> LineBreakGroups { get; }
    // Block content flattened into a table cell retains its authored keeps.
    internal IReadOnlyList<HtmlRenderAvoidBreakRange> AvoidBreakRanges { get; }
    internal IReadOnlyList<HtmlRenderContinuationGroup> ContinuationGroups { get; }
    internal IReadOnlyList<HtmlRenderTrailingGroup> TrailingGroups { get; }
}
