using System.Collections.ObjectModel;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Backend-neutral result shared by HTML image and PDF export.
/// </summary>
public sealed class HtmlRenderDocument : OfficeConversionReport {
    private readonly ReadOnlyCollection<HtmlRenderPage> _pages;
    private readonly OfficeFontFaceCollection _fonts;
    // Layout passes discard some documents unread, so the walk over every visual waits for a reader.
    private readonly Lazy<ReadOnlyCollection<HtmlRenderHeading>> _headings;
    private readonly HtmlDiagnosticReport _diagnosticReport;
    private readonly IReadOnlyDictionary<int, HtmlRenderBookmarkDefinition>? _bookmarks;

    internal HtmlRenderDocument(HtmlRenderMode mode, IEnumerable<HtmlRenderPage> pages, HtmlDiagnosticReport diagnostics, OfficeFontFaceCollection? fonts = null, HtmlRenderMetadata? metadata = null, IReadOnlyDictionary<int, HtmlRenderBookmarkDefinition>? bookmarks = null, int? sourceImagesMissingNames = null)
        : this(mode, pages, diagnostics, fonts, metadata, bookmarks, sourceImagesMissingNames, headings: null) {
    }

    // A copy over the same pages keeps their headings instead of walking the visuals again.
    private HtmlRenderDocument(HtmlRenderMode mode, IEnumerable<HtmlRenderPage> pages, HtmlDiagnosticReport diagnostics, OfficeFontFaceCollection? fonts, HtmlRenderMetadata? metadata, IReadOnlyDictionary<int, HtmlRenderBookmarkDefinition>? bookmarks, int? sourceImagesMissingNames, Lazy<ReadOnlyCollection<HtmlRenderHeading>>? headings) {
        Mode = mode;
        _pages = new List<HtmlRenderPage>(pages ?? throw new ArgumentNullException(nameof(pages))).AsReadOnly();
        if (_pages.Count == 0) {
            throw new ArgumentException("A rendered HTML document requires at least one surface.", nameof(pages));
        }

        _diagnosticReport = (diagnostics ?? throw new ArgumentNullException(nameof(diagnostics))).Clone();
        // Renderer warnings have always been loss-bearing under ThrowIfLoss.
        // Materialize that contract in the shared report before image/PDF adapters
        // consume it, rather than letting each adapter reinterpret severity.
        for (int index = 0; index < _diagnosticReport.Count; index++) {
            HtmlDiagnostic diagnostic = _diagnosticReport[index];
            if (diagnostic.LossKind != OfficeConversionLossKind.None) continue;
            OfficeConversionLossKind lossKind = diagnostic.Severity == OfficeDiagnosticSeverity.Error
                ? OfficeConversionLossKind.Failure
                : diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                    ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.None;
            if (lossKind != OfficeConversionLossKind.None) {
                _diagnosticReport.Replace(index, diagnostic.WithLossKind(lossKind));
            }
        }
        _fonts = fonts?.Clone() ?? new OfficeFontFaceCollection();
        _bookmarks = bookmarks;
        SourceImagesMissingNames = sourceImagesMissingNames;
        Metadata = metadata ?? new HtmlRenderMetadata(null, null);
        _headings = headings ?? new Lazy<ReadOnlyCollection<HtmlRenderHeading>>(() => BuildHeadings(_pages, bookmarks).AsReadOnly());
    }

    /// <summary>Layout mode used to produce the result.</summary>
    public HtmlRenderMode Mode { get; }

    /// <summary>Rendered pages, or one page for continuous output.</summary>
    public IReadOnlyList<HtmlRenderPage> Pages => _pages;

    /// <summary>NativeDiagnostics emitted while parsing, laying out, and preparing paint operations.</summary>
    public IReadOnlyList<HtmlDiagnostic> NativeDiagnostics => _diagnosticReport.Diagnostics;

    /// <summary>Category-preserving HTML resource, layout, font, SVG, and bridge diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics =>
        Array.AsReadOnly(_diagnosticReport.Select(HtmlFidelityProjection.From).ToArray());

    /// <summary>
    /// Whether rendering reported an approximation, omission, or failure. Renderer warnings are
    /// deliberately treated as loss unless they are informational diagnostics.
    /// </summary>
    public override bool HasLoss => _diagnosticReport.Any(static diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None);

    /// <summary>Throws with the complete structured report when the render was not lossless.</summary>
    protected override OfficeConversionException CreateLossException() => new HtmlConversionException(NativeDiagnostics);


    internal HtmlDiagnosticReport DiagnosticReport => _diagnosticReport;

    // Captured before layout from the resolved source styles; selection and clipping
    // do not change the source authoring contract. Null means no source was inspected.
    internal int? SourceImagesMissingNames { get; }

    internal HtmlRenderDocument WithSourceAccessibilityEvidence(int imagesMissingNames) =>
        new(Mode, _pages, _diagnosticReport, _fonts, Metadata, _bookmarks, imagesMissingNames, _headings);

    /// <summary>Independent snapshot of scoped font faces retained for image and PDF backends.</summary>
    public OfficeFontFaceCollection Fonts => _fonts.Clone();

    /// <summary>Source document metadata retained for image and PDF adapters.</summary>
    public HtmlRenderMetadata Metadata { get; }

    /// <summary>Source headings retained in document order for navigation-capable backends.</summary>
    public IReadOnlyList<HtmlRenderHeading> Headings => _headings.Value;

    /// <summary>Concatenated logical searchable text retained by the shared render model.</summary>
    public string Text => string.Join("\n", _pages.SelectMany(page => EnumerateLogicalText(page.Scene)));

    internal HtmlRenderDocument Project(IEnumerable<HtmlRenderPage> pages, HtmlRenderMode mode) =>
        new(mode, pages, _diagnosticReport, _fonts, Metadata, _bookmarks, SourceImagesMissingNames);

    internal HtmlRenderDocument WithFonts(OfficeFontFaceCollection fonts, IEnumerable<HtmlRenderPage> pages) =>
        new(Mode, pages, _diagnosticReport, fonts, Metadata, _bookmarks, SourceImagesMissingNames);

    internal HtmlRenderDocument WithAdditionalDiagnostics(IEnumerable<HtmlDiagnostic> diagnostics) {
        ArgumentNullException.ThrowIfNull(diagnostics);
        HtmlDiagnosticReport report = _diagnosticReport.Clone();
        report.AddRange(diagnostics);
        return new HtmlRenderDocument(Mode, _pages, report, _fonts, Metadata, _bookmarks, SourceImagesMissingNames, _headings);
    }

    private static IEnumerable<string> EnumerateLogicalText(IEnumerable<HtmlRenderVisual> visuals) {
        List<HtmlRenderVisual> ordered = OrderForLogicalText(visuals).ToList();
        var scopes = ordered.Where(visual => visual.SourceOrderScope != null
            && visual is not HtmlRenderLogicalTextGroup
            && visual is not HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact })
            .ToLookup(visual => visual.SourceOrderScope!);
        var emittedScopes = new HashSet<HtmlRenderSourceOrderScope>();
        foreach (HtmlRenderVisual visual in ordered) {
            if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact }) {
                continue;
            }
            if (visual is HtmlRenderLogicalTextGroup logicalTextGroup) {
                if (logicalTextGroup.LogicalScope?.PreserveBlockSeparators == true || !ContainsArtifactVisual(logicalTextGroup.Visuals)) {
                    if (logicalTextGroup.Text.Length > 0) yield return logicalTextGroup.Text;
                } else {
                    string visibleText = string.Concat(EnumerateLogicalText(logicalTextGroup.Visuals));
                    if (visibleText.Length > 0) yield return visibleText;
                }
                continue;
            }
            if (visual.SourceOrderScope is HtmlRenderSourceOrderScope scope) {
                if (!emittedScopes.Add(scope)) continue;
                // Stack promotion can split one viewport into several paint
                // envelopes. Reunite only this page's sibling fragments before
                // entering the embedded document's own coordinate space.
                IEnumerable<HtmlRenderVisual> scopedChildren = scopes[scope]
                    .SelectMany(fragment => ChildVisuals(fragment) ?? Array.Empty<HtmlRenderVisual>());
                foreach (string textValue in EnumerateLogicalText(scopedChildren)) yield return textValue;
                continue;
            }
            if (visual is HtmlRenderText text) {
                yield return text.Text;
                continue;
            }

            IEnumerable<HtmlRenderVisual>? children = ChildVisuals(visual);
            if (children == null) continue;
            foreach (string textValue in EnumerateLogicalText(children)) yield return textValue;
        }
    }

    private static IEnumerable<HtmlRenderVisual> OrderForLogicalText(IEnumerable<HtmlRenderVisual> visuals) {
        List<HtmlRenderVisual> ordered = visuals.OrderBy(item => item.PaintOrder).ToList();
        // Semantic, clip and effect envelopes own paint, rather than one atomic
        // text value. A lifted positioned descendant must still interleave with
        // their ordinary text. Keep actual logical-text replacements atomic.
        var sourceOwners = EnumerateLogicalTextOwners(ordered).Select((visual, sequence) => {
            int? logicalOrder = ResolveLogicalTextOrder(visual, out bool containsText, out int? sourceOrder);
            return (Visual: visual, SourceOrder: sourceOrder, LogicalOrder: logicalOrder, ContainsText: containsText, Sequence: sequence);
        }).ToList();
        // Positioned layout can be cached before or after surrounding flow. DOM
        // coordinates share one ordering space; layout-discovery counters do not.
        if (sourceOwners.Any(owner => owner.ContainsText)
            && sourceOwners.All(owner => !owner.ContainsText || owner.SourceOrder.HasValue)) return sourceOwners
            .OrderBy(owner => owner.SourceOrder ?? int.MaxValue)
            .ThenBy(owner => owner.LogicalOrder ?? int.MaxValue)
            .ThenBy(owner => owner.Sequence)
            .Select(owner => owner.Visual);

        var logicalOrders = new Dictionary<HtmlRenderVisual, int?>();
        bool hasLogicalText = false;
        bool allTextIsOrdered = true;
        foreach (HtmlRenderVisual visual in ordered) {
            int? logicalOrder = ResolveLogicalTextOrder(visual, out bool containsText, out _);
            logicalOrders[visual] = logicalOrder;
            hasLogicalText |= containsText;
            if (containsText && !logicalOrder.HasValue) allTextIsOrdered = false;
        }
        if (!hasLogicalText || !allTextIsOrdered) return ordered;
        return ordered
            .OrderBy(visual => logicalOrders[visual] ?? int.MaxValue)
            .ThenBy(visual => visual.PaintOrder);
    }

    private static IEnumerable<HtmlRenderVisual> EnumerateLogicalTextOwners(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals.OrderBy(item => item.PaintOrder)) {
            if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact }) continue;
            if (visual.SourceOrderScope != null
                || visual is HtmlRenderText or HtmlRenderLogicalTextGroup
                || visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Formula }) {
                // Embedded documents keep their parent source entry. Formulas
                // own the DOM coordinate of drawing-backed text replacements.
                yield return visual;
                continue;
            }
            IEnumerable<HtmlRenderVisual>? children = ChildVisuals(visual);
            if (children == null) continue;
            foreach (HtmlRenderVisual child in EnumerateLogicalTextOwners(children)) yield return child;
        }
    }

    private static int? ResolveLogicalTextOrder(HtmlRenderVisual visual, out bool containsText, out int? sourceOrder) {
        sourceOrder = null;
        if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact }) {
            containsText = false;
            return null;
        }
        if (visual is HtmlRenderText text) {
            containsText = true;
            sourceOrder = text.SemanticSourceOrder;
            return text.LogicalTextOrder;
        }
        if (visual is HtmlRenderLogicalTextGroup { IsFlowAnchor: true }) {
            containsText = false;
            return null;
        }
        IEnumerable<HtmlRenderVisual>? children = ChildVisuals(visual);
        if (children == null) {
            containsText = false;
            return null;
        }
        containsText = visual is HtmlRenderLogicalTextGroup;
        int? order = null;
        foreach (HtmlRenderVisual child in children) {
            int? childOrder = ResolveLogicalTextOrder(child, out bool childContainsText, out int? childSourceOrder);
            containsText |= childContainsText;
            // A positioned visual keeps its own logical position. Only its
            // contribution to an ordinary containing group's aggregate is omitted,
            // so an early cached child cannot move that whole group forward.
            if (child.IsOutOfFlowPaint && !visual.IsOutOfFlowPaint) continue;
            if (childOrder.HasValue && (!order.HasValue || childOrder.Value < order.Value)) order = childOrder;
            if (childSourceOrder.HasValue && (!sourceOrder.HasValue || childSourceOrder.Value < sourceOrder.Value)) sourceOrder = childSourceOrder;
        }
        sourceOrder = visual.SemanticSourceOrder
            ?? (visual is HtmlRenderSemanticGroup semanticGroup ? semanticGroup.LogicalOrder : null)
            ?? sourceOrder;
        return order;
    }

    private static bool ContainsArtifactVisual(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact }) return true;
            IEnumerable<HtmlRenderVisual>? children = ChildVisuals(visual);
            if (children != null && ContainsArtifactVisual(children)) return true;
        }
        return false;
    }

    private static IEnumerable<HtmlRenderVisual> EnumerateVisuals(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            yield return visual;
            if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact }) {
                continue;
            }
            IEnumerable<HtmlRenderVisual>? children = ChildVisuals(visual);
            if (children == null) continue;
            foreach (HtmlRenderVisual child in EnumerateVisuals(children)) yield return child;
        }
    }

    private static IReadOnlyList<HtmlRenderVisual>? ChildVisuals(HtmlRenderVisual visual) => visual is HtmlRenderClipGroup clipGroup
        ? clipGroup.Visuals
        : visual is HtmlRenderPathClipGroup pathClipGroup
            ? pathClipGroup.Visuals
        : visual is HtmlRenderEffectGroup effectGroup ? effectGroup.Visuals
        : visual is HtmlRenderSemanticGroup semanticGroup ? semanticGroup.Visuals
        : visual is HtmlRenderLayoutRegion layoutRegion ? layoutRegion.Visuals
        : visual is HtmlRenderLogicalTextGroup logicalTextGroup ? logicalTextGroup.Visuals
        : visual is HtmlRenderFormField formField ? formField.Visuals : null;

    private static List<HtmlRenderHeading> BuildHeadings(IReadOnlyList<HtmlRenderPage> pages, IReadOnlyDictionary<int, HtmlRenderBookmarkDefinition>? bookmarks) {
        var fragments = new List<(int NodeId, int Level, string Text, int PageNumber, double X, double Y, int Order, int? LogicalOrder, bool IsAnchor)>();
        var anchors = new List<(HtmlRenderBookmarkAnchor Anchor, OfficePoint Point)>();
        var texts = new List<HtmlRenderTextFragment>();
        foreach (HtmlRenderPage page in pages) {
            anchors.Clear();
            CollectBookmarkAnchors(page.Scene, OfficeTransform.Identity, anchors);
            foreach (var (anchor, point) in anchors) {
                if (bookmarks == null || !bookmarks.TryGetValue(anchor.SemanticNodeId, out HtmlRenderBookmarkDefinition? definition) || definition.Suppressed) continue;
                fragments.Add((anchor.SemanticNodeId, definition.Level, anchor.Text, page.PageNumber, point.X, point.Y, anchor.PaintOrder, null, true));
            }
            texts.Clear();
            CollectTextFragments(page.Scene, OfficeTransform.Identity, texts, bookmarks);
            foreach (HtmlRenderTextFragment text in texts) {
                if (!text.SemanticNodeId.HasValue) continue;
                bool automatic = HtmlRenderHeading.TryGetLevel(text.SemanticRole, out int level);
                if (bookmarks != null && bookmarks.TryGetValue(text.SemanticNodeId.Value, out HtmlRenderBookmarkDefinition? definition)) {
                    if (definition.Suppressed) continue;
                    level = definition.Level;
                } else if (!automatic) continue;
                fragments.Add((text.SemanticNodeId.Value, level, text.Text, page.PageNumber, text.X, text.Y, text.PaintOrder, text.LogicalOrder, false));
            }
        }

        var headings = new List<HtmlRenderHeading>();
        foreach (IGrouping<int, (int NodeId, int Level, string Text, int PageNumber, double X, double Y, int Order, int? LogicalOrder, bool IsAnchor)> group in fragments
            .GroupBy(item => item.NodeId)
            .OrderBy(group => bookmarks != null && bookmarks.TryGetValue(group.Key, out HtmlRenderBookmarkDefinition? definition)
                ? definition.SourceOrder
                : int.MaxValue)) {
            var ordered = group
                .OrderBy(item => item.LogicalOrder ?? int.MaxValue)
                .ThenBy(item => item.PageNumber)
                .ThenBy(item => item.Order)
                .ThenBy(item => item.Y)
                .ThenBy(item => item.X)
                .ToList();
            // Navigation targets the element's anchor, not the font's paint carrier.
            // PDF font metrics can move a text fragment above its CSS line box.
            var first = ordered.FirstOrDefault(item => item.IsAnchor);
            if (!first.IsAnchor) first = ordered[0];
            string renderedText = string.Concat(ordered.Where(item => !item.IsAnchor).Select(item => item.Text)).Trim();
            string anchorText = ordered.Where(item => item.IsAnchor).Select(item => item.Text.Trim()).FirstOrDefault(text => text.Length > 0) ?? string.Empty;
            string headingText = anchorText.Length > 0 ? anchorText : renderedText;
            if (headingText.Length == 0) continue;
            HtmlRenderBookmarkDefinition? definition = null;
            bookmarks?.TryGetValue(first.NodeId, out definition);
            string label = string.IsNullOrWhiteSpace(definition?.Label) ? headingText : definition!.Label!;
            headings.Add(new HtmlRenderHeading(first.NodeId, first.Level, label, first.PageNumber, first.X, first.Y, definition?.State ?? HtmlRenderBookmarkState.Default));
        }

        return headings;
    }

    // Collected into one list rather than nested iterators: every page visual is visited. The walk
    // keeps its own stack, so it does not depend on the caller's thread stack for deep documents.
    private static void CollectBookmarkAnchors(
        IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform,
        List<(HtmlRenderBookmarkAnchor Anchor, OfficePoint Point)> anchors) {
        var pending = new Stack<VisualWalkFrame>();
        pending.Push(new VisualWalkFrame(visuals, transform));
        while (pending.Count > 0) {
            VisualWalkFrame frame = pending.Pop();
            if (frame.Index >= frame.Visuals.Count) continue;
            HtmlRenderVisual visual = frame.Visuals[frame.Index];
            pending.Push(frame.Next());
            if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact }) continue;
            if (visual is HtmlRenderBookmarkAnchor anchor) {
                anchors.Add((anchor, frame.Transform.TransformPoint(new OfficePoint(anchor.X, anchor.Y))));
            }
            IReadOnlyList<HtmlRenderVisual>? children = ChildVisuals(visual);
            if (children == null) continue;
            pending.Push(new VisualWalkFrame(children, visual is HtmlRenderEffectGroup effect
                ? effect.Transform.Then(frame.Transform) : frame.Transform));
        }
    }

    private readonly struct VisualWalkFrame {
        internal VisualWalkFrame(IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform, int index = 0) {
            Visuals = visuals;
            Transform = transform;
            Index = index;
        }

        internal IReadOnlyList<HtmlRenderVisual> Visuals { get; }
        internal OfficeTransform Transform { get; }
        internal int Index { get; }

        internal VisualWalkFrame Next() => new(Visuals, Transform, Index + 1);
    }

    // Only fragments that can name a heading are kept: an automatic heading role or a bookmark definition.
    private static bool CanNameHeading(string? semanticRole, int? semanticNodeId,
        IReadOnlyDictionary<int, HtmlRenderBookmarkDefinition>? bookmarks) =>
        semanticNodeId.HasValue
        && (HtmlRenderHeading.TryGetLevel(semanticRole, out _) || bookmarks != null && bookmarks.ContainsKey(semanticNodeId.Value));

    private static void CollectTextFragments(
        IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform, List<HtmlRenderTextFragment> fragments,
        IReadOnlyDictionary<int, HtmlRenderBookmarkDefinition>? bookmarks) {
        var pending = new Stack<VisualWalkFrame>();
        pending.Push(new VisualWalkFrame(InPaintOrder(visuals), transform));
        while (pending.Count > 0) {
            VisualWalkFrame frame = pending.Pop();
            if (frame.Index >= frame.Visuals.Count) continue;
            HtmlRenderVisual visual = frame.Visuals[frame.Index];
            pending.Push(frame.Next());
            transform = frame.Transform;
            if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact }) {
                continue;
            }
            if (visual is HtmlRenderLogicalTextGroup logicalTextGroup) {
                HtmlRenderText? representative = EnumerateVisuals(logicalTextGroup.Visuals).OfType<HtmlRenderText>().FirstOrDefault();
                if (representative != null && CanNameHeading(representative.SemanticRole, representative.SemanticNodeId, bookmarks)) {
                    OfficePoint point = transform.TransformPoint(new OfficePoint(logicalTextGroup.X, logicalTextGroup.Y));
                    fragments.Add(new HtmlRenderTextFragment(
                        logicalTextGroup.Text,
                        representative.SemanticRole,
                        representative.SemanticNodeId,
                        point.X,
                        point.Y,
                        logicalTextGroup.PaintOrder,
                        representative.SemanticFragmentOrder));
                }
                continue;
            }
            if (visual is HtmlRenderText text) {
                if (!CanNameHeading(text.SemanticRole, text.SemanticNodeId, bookmarks)) continue;
                OfficePoint point = transform.TransformPoint(new OfficePoint(text.X, text.Y));
                fragments.Add(new HtmlRenderTextFragment(text.Text, text.SemanticRole, text.SemanticNodeId, point.X, point.Y, text.PaintOrder, text.SemanticFragmentOrder));
                continue;
            }

            IReadOnlyList<HtmlRenderVisual>? children = ChildVisuals(visual);
            if (children == null) continue;
            pending.Push(new VisualWalkFrame(InPaintOrder(children), visual is HtmlRenderEffectGroup effect
                ? effect.Transform.Then(transform) : transform));
        }
    }

    // Child lists are normally already in paint order; OrderBy is stable, so skip it then.
    private static IReadOnlyList<HtmlRenderVisual> InPaintOrder(IReadOnlyList<HtmlRenderVisual> visuals) {
        bool ordered = true;
        for (int index = 1; index < visuals.Count && ordered; index++) ordered = visuals[index - 1].PaintOrder <= visuals[index].PaintOrder;
        return ordered ? visuals : visuals.OrderBy(item => item.PaintOrder).ToArray();
    }

    private readonly struct HtmlRenderTextFragment {
        internal HtmlRenderTextFragment(string text, string? semanticRole, int? semanticNodeId, double x, double y, int paintOrder, int? logicalOrder) {
            Text = text;
            SemanticRole = semanticRole;
            SemanticNodeId = semanticNodeId;
            X = x;
            Y = y;
            PaintOrder = paintOrder;
            LogicalOrder = logicalOrder;
        }

        internal string Text { get; }
        internal string? SemanticRole { get; }
        internal int? SemanticNodeId { get; }
        internal double X { get; }
        internal double Y { get; }
        internal int PaintOrder { get; }
        internal int? LogicalOrder { get; }
    }
}
