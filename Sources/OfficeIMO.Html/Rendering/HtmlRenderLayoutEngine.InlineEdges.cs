using AngleSharp.Dom;
using System.Globalization;

namespace OfficeIMO.Html;

// Each layout pass owns its scopes. Painted glyph/atomic widths remain positive;
// these signed advances describe the space consumed by their enclosing inline boxes.
internal sealed class HtmlInlineEdgeScope {
    internal HtmlInlineEdgeScope(IElement element, HtmlRenderBoxStyle style, double paintOffsetX, string? generatedSource = null) {
        Element = element;
        GeneratedSource = generatedSource;
        Style = style;
        LeftEdge = style.MarginLeft + style.PaddingLeft + style.BorderLeftWidth;
        RightEdge = style.MarginRight + style.PaddingRight + style.BorderRightWidth;
        // The box's own direction decides which physical side its first line has (CSS 2.1 8.6).
        RightToLeft = style.Direction == "rtl";
        Start = RightToLeft ? RightEdge : LeftEdge;
        End = RightToLeft ? LeftEdge : RightEdge;
        Clone = style.BoxDecorationBreak == "clone";
        PaintOffsetX = paintOffsetX;
    }
    internal IElement Element { get; }
    /// <summary>The element whose inline box these edges belong to, or null for a pseudo-element's box.</summary>
    internal IElement? Owner => GeneratedSource == null ? Element : null;
    /// <summary>Source description of the inline pseudo-element that owns these edges.</summary>
    internal string? GeneratedSource { get; }
    internal bool HasPaintedFragment { get; set; }
    internal HtmlRenderBoxStyle Style { get; }
    internal double LeftEdge { get; }
    internal double RightEdge { get; }
    internal bool RightToLeft { get; }
    internal double Start { get; }
    internal double End { get; }
    internal bool Clone { get; }
    internal double PaintOffsetX { get; }
    internal object? FirstContent { get; set; }
    internal object? LastContent { get; set; }
    internal bool Closed { get; set; }
}

internal sealed class HtmlInlineEdgeBoundary {
    internal HtmlInlineEdgeBoundary(HtmlInlineEdgeScope scope, bool opening) {
        Scope = scope;
        Opening = opening;
    }
    internal HtmlInlineEdgeScope Scope { get; }
    internal bool Opening { get; }
}

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly HashSet<IElement> _reportedInlineEdgeFallbacks = new();
    private readonly Dictionary<HtmlInlineEdgeScope, List<(double Left, double Right)>> _currentInlineEdgeGeometry = new();

    /// <summary>The part of an inline box on this line that holds a position. Reordered text can stand between two parts.</summary>
    private bool TryGetInlineBoxPart(HtmlInlineEdgeScope scope, double x, out (double Left, double Right) part) {
        part = default;
        if (!_currentInlineEdgeGeometry.TryGetValue(scope, out List<(double Left, double Right)>? parts)) return false;
        part = parts[0];
        // Negative margins can move a later part before an earlier one, so the position decides, not the order.
        foreach ((double Left, double Right) candidate in parts) {
            if (x >= candidate.Left - 0.0001D && x <= candidate.Right + 0.0001D) part = candidate;
        }
        return true;
    }
    private HtmlInlineEdgeScope? ResolveInlineEdgeScope(IElement element, HtmlRenderBoxStyle style, double paintOffsetX, string? generatedSource = null) {
        if (style.Display != "inline" || style.MarginLeft == 0D && style.MarginRight == 0D && style.HorizontalInsets == 0D
            && (generatedSource == null || !HasInlineBoxPaint(style))) return null;
        if (style.WritingMode != "horizontal-tb") {
            if (_reportedInlineEdgeFallbacks.Add(element)) _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.InlinePaintEffectUnsupported,
                "Horizontal inline box advances require a horizontal formatting context; decoration paint retains its diagnosed fallback.",
                OfficeDiagnosticSeverity.Warning, generatedSource ?? HtmlRenderStyleResolver.DescribeSource(element),
                "inline-edges;writing-mode=" + style.WritingMode,
                OfficeConversionLossKind.Approximation);
            return null;
        }
        return new HtmlInlineEdgeScope(element, style, paintOffsetX, generatedSource);
    }

    /// <summary>Reports boxes that repeat their edges on parts split by reordering: the line has room for one pair of edges only.</summary>
    private void ReportSplitClonedInlineBoxes() {
        foreach (KeyValuePair<HtmlInlineEdgeScope, List<(double Left, double Right)>> entry in _currentInlineEdgeGeometry) {
            HtmlInlineEdgeScope scope = entry.Key;
            if (!scope.Clone || entry.Value.Count < 2 || scope.Style.HorizontalInsets == 0D || !_reportedInlineEdgeFallbacks.Add(scope.Element)) continue;
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.InlinePaintEffectUnsupported,
                "The repeated edges of an inline box that text reordering splits cover the text beside them.",
                OfficeDiagnosticSeverity.Warning, scope.GeneratedSource ?? HtmlRenderStyleResolver.DescribeSource(scope.Element),
                "inline-edges;box-decoration-break=clone;parts=" + entry.Value.Count.ToString(CultureInfo.InvariantCulture),
                OfficeConversionLossKind.Approximation);
        }
    }

    private static HtmlInlineRun CreateInlineEdgeBoundary(HtmlInlineEdgeScope scope, bool opening,
        string? link, double paintOffsetX, double paintOffsetY) =>
        new(string.Empty, scope.Style, link, scope.GeneratedSource ?? HtmlRenderStyleResolver.DescribeSource(scope.Element),
            paintOffsetX, paintOffsetY, scope.Element) {
            InlineEdgeBoundary = new HtmlInlineEdgeBoundary(scope, opening)
        };

    private static void PrepareInlineEdgeScopes(IReadOnlyList<HtmlInlineRun> runs) {
        List<HtmlInlineEdgeScope>? scopes = null;
        for (int position = 0; position < runs.Count; position++) {
            HtmlInlineRun run = runs[position];
            HtmlInlineEdgeBoundary? boundary = run.InlineEdgeBoundary;
            if (boundary?.Opening == true) {
                boundary.Scope.FirstContent = null;
                boundary.Scope.LastContent = null;
                boundary.Scope.Closed = false;
                boundary.Scope.HasPaintedFragment = false;
                (scopes ??= new List<HtmlInlineEdgeScope>()).Add(boundary.Scope);
            }
            run.InlineEdgeScopes = scopes == null || scopes.Count == 0 ? Array.Empty<HtmlInlineEdgeScope>() : scopes.ToArray();
            run.InlineTokenEndsRun = true;
            if (boundary?.Opening == false && scopes?.Count > 0) scopes.RemoveAt(scopes.Count - 1);
        }
        double followingClosingAdvance = 0D;
        for (int index = runs.Count - 1; index >= 0; index--) {
            HtmlInlineRun candidate = runs[index];
            candidate.InlineClosingAdvance = followingClosingAdvance;
            if (candidate.InlineEdgeBoundary is { Opening: false } closing) {
                if (!closing.Scope.Clone) followingClosingAdvance += closing.Scope.End;
            } else if (candidate.RunningStringElement == null && candidate.RunningElementAssignment == null
                && !candidate.IsFlowMarker && !candidate.IsBidiBoundary && candidate.PositionedMarkerElement == null) {
                followingClosingAdvance = 0D;
            }
        }
    }

    /// <summary>
    /// Paints the part of each inline pseudo-element box that lies on this line, before the text it encloses.
    /// Pseudo-elements have no element of their own, so the owner decoration pass doesn't see them.
    /// </summary>
    private void AddGeneratedInlineBoxPaint(InlineLine line, HtmlInlineRun run, double baselineY,
        ICollection<HtmlRenderVisual> visuals, IDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals, IElement? formattingContainer) {
        foreach (HtmlInlineEdgeScope scope in run.InlineEdgeScopes) {
            HtmlRenderBoxStyle style = scope.Style;
            if (scope.GeneratedSource == null || !HasInlineBoxPaint(style)
                || !_currentInlineEdgeGeometry.TryGetValue(scope, out var parts)) continue;
            // The first segment paints every part of the box on this line.
            _currentInlineEdgeGeometry.Remove(scope);
            HtmlTextFaceMetrics? face = ResolveTextFaceMetrics(string.Empty, style);
            double height = IsUsableTextFaceMetrics(face) ? face!.Value.Height : style.Font.Size * 1.15D;
            double ascent = IsUsableTextFaceMetrics(face) ? face!.Value.BaselineOffset : style.Font.Size * 0.92D;
            // A continuation on a later page starts inside the box, after its real start.
            bool start = scope.Clone || !scope.HasPaintedFragment && !ReferenceEquals(scope.FirstContent, scope);
            bool end = scope.Clone || line.EndsInlineScope(scope);
            scope.HasPaintedFragment = true;
            var paint = new List<HtmlRenderVisual>();
            for (int index = 0; index < parts.Count; index++) {
                bool startPart = start && (scope.Clone || index == (scope.RightToLeft ? parts.Count - 1 : 0));
                bool endPart = end && (scope.Clone || index == (scope.RightToLeft ? 0 : parts.Count - 1));
                HtmlRenderBoxStyle fragmentStyle = CreateInlineFragmentPaintStyle(style, startPart, endPart);
                InlineFragmentRect box = ExpandInlineFragmentToBorderBox(new InlineFragmentRect(parts[index].Left, baselineY - ascent,
                    Math.Max(0D, parts[index].Right - parts[index].Left), height), fragmentStyle, startPart, endPart);
                AddGeneratedBoxPaint(paint, fragmentStyle, box.X, box.Y, box.Width, box.Height, scope.Element, scope.GeneratedSource);
                AddGeneratedBoxOutlinePaint(paint, fragmentStyle, box.X, box.Y, box.Width, box.Height, scope.Element, scope.GeneratedSource);
            }
            foreach (HtmlRenderVisual visual in paint) {
                AddInlineOwnedVisual(visuals, ownedVisuals,
                    visual.TranslateRelativePaint(run.PaintOffsetX, run.PaintOffsetY, visuals.Count), run.OwnerElement, formattingContainer);
            }
        }
    }

    private static void MarkSkippedInlineEdges(HtmlInlineRun run) {
        foreach (HtmlInlineEdgeScope scope in run.InlineEdgeScopes) {
            scope.FirstContent ??= scope; // A sliced continuation has already consumed its real start.
        }
    }

    private static bool ProcessInlineEdgeBoundary(HtmlInlineRun run, InlineLine line) {
        if (run.InlineEdgeBoundary == null) return false;
        if (!run.InlineEdgeBoundary.Opening) line.CloseInlineScope(run);
        return true;
    }

    private sealed partial class InlineLine {
        // Shared while empty: most lines have no inline box edges. Only AddInlineEdge creates a line's own map.
        private static readonly Dictionary<HtmlInlineEdgeScope, InlineEdgeFragment> NoInlineEdges = new();
        private Dictionary<HtmlInlineEdgeScope, InlineEdgeFragment> _inlineEdges = NoInlineEdges;

        private void AddInlineEdge(HtmlInlineEdgeScope scope, InlineEdgeFragment fragment) {
            if (ReferenceEquals(_inlineEdges, NoInlineEdges)) _inlineEdges = new Dictionary<HtmlInlineEdgeScope, InlineEdgeFragment>();
            _inlineEdges.Add(scope, fragment);
        }

        /// <summary>
        /// Gives each inline box on this line the edges it has here, at the physical ends of its content in paint
        /// order, and records where each unbroken part of that content starts and ends. The segments are those of the line from left to
        /// right, after any reordering. The line's width doesn't change.
        /// </summary>
        internal void PlaceInlineScopes(IReadOnlyList<InlineSegment> visual, double start,
            IDictionary<HtmlInlineEdgeScope, List<(double Left, double Right)>> positions) {
            positions.Clear();
            // Most lines have no inline box edges; then no segment slot is read.
            if (_inlineEdges.Count == 0) return;
            var ends = new Dictionary<HtmlInlineEdgeScope, (InlineSegment First, InlineSegment Last)>();
            var parts = new List<(HtmlInlineEdgeScope Scope, InlineSegment First, InlineSegment Last)>();
            var open = new Dictionary<HtmlInlineEdgeScope, int>();
            foreach (InlineSegment segment in visual) {
                segment.LeadingAdvance = 0D;
                segment.TrailingAdvance = 0D;
                if (!ContributesFlowContent(segment.Run)) continue;
                foreach (HtmlInlineEdgeScope scope in segment.Run.InlineEdgeScopes) {
                    if (!_inlineEdges.ContainsKey(scope)) continue;
                    ends[scope] = (ends.TryGetValue(scope, out var known) ? known.First : segment, segment);
                    if (open.TryGetValue(scope, out int part)) parts[part] = (scope, parts[part].First, segment);
                    else {
                        open.Add(scope, parts.Count);
                        parts.Add((scope, segment, segment));
                    }
                }
                foreach (HtmlInlineEdgeScope scope in open.Keys.Where(scope => !segment.Run.InlineEdgeScopes.Contains(scope)).ToArray()) open.Remove(scope);
            }
            foreach (KeyValuePair<HtmlInlineEdgeScope, (InlineSegment First, InlineSegment Last)> entry in ends) {
                if (HasEdge(entry.Key, left: true)) entry.Value.First.LeadingAdvance += entry.Key.LeftEdge;
                if (HasEdge(entry.Key, left: false)) entry.Value.Last.TrailingAdvance += entry.Key.RightEdge;
            }
            var slots = new Dictionary<InlineSegment, (double Before, double After)>();
            double cursor = start;
            foreach (InlineSegment segment in visual) {
                slots[segment] = (cursor, cursor + segment.Advance);
                cursor += segment.Advance;
            }
            foreach ((HtmlInlineEdgeScope partScope, InlineSegment first, InlineSegment last) in parts) {
                double left = slots[first].Before;
                foreach (HtmlInlineEdgeScope ancestor in first.Run.InlineEdgeScopes) {
                    if (ends.TryGetValue(ancestor, out var parent) && ReferenceEquals(parent.First, first)
                        && HasEdge(ancestor, left: true)) left += ancestor.LeftEdge;
                    if (ReferenceEquals(ancestor, partScope)) break;
                }
                double right = slots[last].After;
                foreach (HtmlInlineEdgeScope ancestor in last.Run.InlineEdgeScopes) {
                    if (ends.TryGetValue(ancestor, out var parent) && ReferenceEquals(parent.Last, last)
                        && HasEdge(ancestor, left: false)) right -= ancestor.RightEdge;
                    if (ReferenceEquals(ancestor, partScope)) break;
                }
                if (!positions.TryGetValue(partScope, out List<(double Left, double Right)>? scopeParts))
                    positions.Add(partScope, scopeParts = new List<(double Left, double Right)>());
                scopeParts.Add((left, right));
            }

            bool HasEdge(HtmlInlineEdgeScope scope, bool left) => scope.Clone || (left != scope.RightToLeft
                ? ReferenceEquals(scope.FirstContent, _inlineEdges[scope].First) : _inlineEdges[scope].Closed);
        }

        internal bool EndsInlineScope(HtmlInlineEdgeScope scope) =>
            _inlineEdges.TryGetValue(scope, out InlineEdgeFragment? fragment) && fragment.Closed;

        internal double PreviewAdvance(HtmlInlineRun run, double contentWidth, bool completesToken = true) {
            double result = Width + contentWidth;
            if (!ContributesFlowContent(run)) return result;
            foreach (HtmlInlineEdgeScope scope in run.InlineEdgeScopes) {
                if (_inlineEdges.ContainsKey(scope)) continue;
                result += PreviewNewInlineScopeAdvance(scope);
            }
            if (completesToken && run.InlineTokenEndsRun) result += run.InlineClosingAdvance;
            return result;
        }

        internal static double PreviewEmptyLineAdvance(HtmlInlineRun run, double contentWidth, bool completesToken = true) {
            double result = contentWidth;
            foreach (HtmlInlineEdgeScope scope in run.InlineEdgeScopes) {
                result += PreviewNewInlineScopeAdvance(scope);
            }
            if (completesToken && run.InlineTokenEndsRun) result += run.InlineClosingAdvance;
            return result;
        }

        private static double PreviewNewInlineScopeAdvance(HtmlInlineEdgeScope scope) =>
            (scope.Clone || scope.FirstContent == null ? scope.Start : 0D) + (scope.Clone ? scope.End : 0D);

        /// <summary>
        /// Predicts content and empty inline closures using private scope sets.
        /// Scope content, segments, and the real line remain untouched.
        /// </summary>
        private sealed class InlineAdvancePreview {
            private readonly HashSet<HtmlInlineEdgeScope> _present;
            private readonly HashSet<HtmlInlineEdgeScope> _closed;

            internal InlineAdvancePreview(InlineLine line) {
                Width = line.Width;
                _present = new HashSet<HtmlInlineEdgeScope>(line._inlineEdges.Keys);
                _closed = new HashSet<HtmlInlineEdgeScope>(line._inlineEdges
                    .Where(entry => entry.Value.Closed).Select(entry => entry.Key));
            }

            internal double Width { get; private set; }

            internal double PreviewContent(HtmlInlineRun run, double contentWidth) {
                double result = Width + contentWidth;
                foreach (HtmlInlineEdgeScope scope in run.InlineEdgeScopes) {
                    if (!_present.Contains(scope)) result += PreviewNewInlineScopeAdvance(scope);
                }
                return result;
            }

            internal void AddContent(HtmlInlineRun run, double contentWidth) {
                Width = PreviewContent(run, contentWidth);
                foreach (HtmlInlineEdgeScope scope in run.InlineEdgeScopes) _present.Add(scope);
            }

            internal void CloseScope(HtmlInlineRun boundaryRun) {
                HtmlInlineEdgeScope scope = boundaryRun.InlineEdgeBoundary!.Scope;
                if (!_present.Contains(scope)) {
                    // Match CloseInlineScope's empty-box path without assigning FirstContent.
                    if (ReferenceEquals(scope.FirstContent, scope)) return;
                    AddContent(boundaryRun, 0D);
                }
                if (_closed.Add(scope) && !scope.Clone) Width += scope.End;
            }
        }

        // Tab stops are measured from the formatting line's start. A cloned end
        // is reserved in Width but moves after the next segment, so it does not
        // precede that segment's text or tab.
        internal double PreviewContentStart(HtmlInlineRun run) {
            double result = Width;
            foreach (HtmlInlineEdgeScope scope in run.InlineEdgeScopes) {
                if (_inlineEdges.ContainsKey(scope)) {
                    if (scope.Clone) result -= scope.End;
                } else if (scope.Clone || scope.FirstContent == null) result += scope.Start;
            }
            return result;
        }

        private void AddInlineEdges(InlineSegment segment) {
            if (!ContributesFlowContent(segment.Run)) return;
            foreach (HtmlInlineEdgeScope scope in segment.Run.InlineEdgeScopes) {
                scope.FirstContent ??= segment;
                if (!scope.Closed) scope.LastContent = segment;
                if (!_inlineEdges.TryGetValue(scope, out InlineEdgeFragment? fragment)) {
                    fragment = new InlineEdgeFragment(segment);
                    AddInlineEdge(scope, fragment);
                    if (scope.Clone || ReferenceEquals(scope.FirstContent, segment)) {
                        segment.LeadingAdvance += scope.Start;
                        Width += scope.Start;
                    }
                    if (scope.Clone) {
                        segment.TrailingAdvance += scope.End;
                        Width += scope.End;
                    }
                } else {
                    if (scope.Clone || fragment.Closed) {
                        fragment.Last.TrailingAdvance -= scope.End;
                        segment.TrailingAdvance += scope.End;
                    }
                    fragment.Last = segment;
                }
                if (scope.Closed && ReferenceEquals(scope.LastContent, segment) && !fragment.Closed) {
                    fragment.Closed = true;
                    if (!scope.Clone) {
                        segment.TrailingAdvance += scope.End;
                        Width += scope.End;
                    }
                }
            }
        }

        internal void CloseInlineScope(HtmlInlineRun boundaryRun) {
            HtmlInlineEdgeScope scope = boundaryRun.InlineEdgeBoundary!.Scope;
            if (!_inlineEdges.TryGetValue(scope, out InlineEdgeFragment? fragment)) {
                // An empty, decorated inline still creates a box and consumes its edges.
                if (ReferenceEquals(scope.FirstContent, scope)) return;
                var empty = new HtmlInlineRun(string.Empty, boundaryRun.Style, boundaryRun.LinkUri,
                    boundaryRun.Source, boundaryRun.PaintOffsetX, boundaryRun.PaintOffsetY, boundaryRun.OwnerElement) {
                    InlineEdgeScopes = boundaryRun.InlineEdgeScopes,
                    InlineStrutStyles = boundaryRun.InlineStrutStyles,
                    IsEmptyInlineBox = true
                };
                Add(new InlineSegment(string.Empty, 0D, empty));
                fragment = _inlineEdges[scope];
            }
            if (fragment.Closed) return;
            scope.Closed = true;
            scope.LastContent = fragment.Last;
            fragment.Closed = true;
            if (!scope.Clone) {
                fragment.Last.TrailingAdvance += scope.End;
                Width += scope.End;
            }
        }

        private void RebuildInlineEdges(InlineSegment removed) {
            foreach (HtmlInlineEdgeScope scope in removed.Run.InlineEdgeScopes) {
                if (ReferenceEquals(scope.FirstContent, removed)) {
                    scope.FirstContent = Segments.FirstOrDefault(segment => ContributesFlowContent(segment.Run) && segment.Run.InlineEdgeScopes.Contains(scope));
                }
                if (ReferenceEquals(scope.LastContent, removed)) {
                    scope.LastContent = Segments.LastOrDefault(segment => ContributesFlowContent(segment.Run) && segment.Run.InlineEdgeScopes.Contains(scope));
                }
            }
            RebuildInlineEdges();
        }

        private void RebuildInlineEdges() {
            _inlineEdges = NoInlineEdges;
            Width = Segments.Sum(segment => segment.Width);
            foreach (InlineSegment segment in Segments) {
                segment.LeadingAdvance = 0D;
                segment.TrailingAdvance = 0D;
                AddInlineEdges(segment);
            }
        }

        private sealed class InlineEdgeFragment {
            internal InlineEdgeFragment(InlineSegment first) { First = first; Last = first; }
            internal InlineSegment First { get; }
            internal InlineSegment Last { get; set; }
            internal bool Closed { get; set; }
        }
    }
}
