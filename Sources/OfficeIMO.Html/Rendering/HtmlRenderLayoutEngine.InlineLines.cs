using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private sealed partial class InlineLine {
        private int _flowContentCount;
        private double _availableWidth;
        private double _indent;
        internal double IndentOffset { get; private set; }

        internal List<InlineSegment> Segments { get; } = new List<InlineSegment>();
        internal double Width { get; private set; }
        internal bool HasFlowContent => _flowContentCount > 0;
        internal bool HasForcedBreak { get; set; }
        /// <summary>The end of the floats that a clearing line break passes, or zero.</summary>
        internal double ClearedBottom { get; set; }
        internal bool HasExplicitPlacement { get; private set; }
        internal double X { get; private set; }
        internal double Y { get; private set; }
        internal double AvailableWidth => Math.Max(0.01D, _availableWidth - _indent);
        internal HtmlRenderBoxStyle? ParagraphStyle { get; set; }
        internal bool EndsWithHyphenation { get; set; }

        internal void Place(double x, double y, double availableWidth) {
            HasExplicitPlacement = true;
            X = Math.Max(0D, x);
            Y = Math.Max(0D, y);
            _availableWidth = Math.Max(0.01D, availableWidth);
        }

        internal void Indent(double indent, bool rightToLeft) {
            _indent = indent;
            IndentOffset = rightToLeft ? 0D : indent;
        }

        internal double ResolveAvailableWidth(double width) => HasExplicitPlacement
            ? AvailableWidth : Math.Max(0.01D, width - _indent);

        internal double ResolveAlignmentOffset(OfficeAlignment alignment, double width) {
            if (_indent == 0D) return ResolveLineOffset(alignment, ResolveAvailableWidth(width), Width);
            // An indent can exceed the line width. Preserve the signed space for
            // alignment so RTL text overflows towards inline-end, not the right.
            double remaining = (HasExplicitPlacement ? _availableWidth : width) - _indent - Width;
            if (alignment == OfficeAlignment.Right) return remaining;
            if (alignment == OfficeAlignment.Center) return remaining / 2D;
            return 0D;
        }

        internal void Add(InlineSegment segment) {
            segment.LeadingAdvance = 0D;
            segment.TrailingAdvance = 0D;
            Segments.Add(segment);
            Width += segment.Width;
            AddInlineEdges(segment);
            if (ContributesFlowContent(segment.Run)) _flowContentCount++;
        }

        /// <summary>Whether white space at the line's end was left out because the text wrapped there.</summary>
        internal bool EndsAtSpace { get; set; }

        internal void RemoveAt(int index) {
            InlineSegment removed = Segments[index];
            if (ContributesFlowContent(removed.Run)) _flowContentCount--;
            Width -= Segments[index].Width;
            Segments.RemoveAt(index);
            if (_inlineEdges.Count > 0) RebuildInlineEdges(removed);
        }

        /// <summary>
        /// Removes fragments being moved to another line while preserving their
        /// scope content anchors, rebuilding the remaining line's edges once.
        /// </summary>
        internal void RemoveRange(int index, int count) {
            for (int offset = 0; offset < count; offset++) {
                InlineSegment removed = Segments[index + offset];
                if (ContributesFlowContent(removed.Run)) _flowContentCount--;
                Width -= removed.Width;
            }
            Segments.RemoveRange(index, count);
            if (_inlineEdges.Count > 0) RebuildInlineEdges();
        }

        // Out-of-flow markers keep their static position segment without
        // creating an in-flow line box or contributing a font strut.
        internal static bool ContributesFlowContent(HtmlInlineRun run) =>
            run.RunningStringElement == null && run.RunningElementAssignment == null
            && run.PositionedMarkerElement == null && !run.IsFlowMarker && !run.IsBidiBoundary;

        internal void SetSegmentWidth(int index, double width) {
            double normalized = Math.Max(0D, width);
            Width += normalized - Segments[index].Width;
            Segments[index].SetWidth(normalized);
        }

        internal double ResolveLineHeight(double fallback) {
            if (!HasFlowContent) return 0D;
            double height = fallback;
            for (int i = 0; i < Segments.Count; i++) {
                if (!ContributesFlowContent(Segments[i].Run)) continue;
                height = Math.Max(height, Segments[i].Run.AtomicBlock?.Height ?? Segments[i].Run.Style.LineHeight);
            }
            if (!SharesAtomicBaseline) {
                // Content-derived atomic baselines retain their separate route.
                // Text-only face metrics are resolved by the layout engine below.
                if (HasAtomicFlowContent
                    && HasMixedTextSizes(Segments[0].Run.Style)) {
                    double textBaseline = 0D;
                    double textDescent = 0D;
                    foreach (InlineSegment segment in Segments) {
                        if (segment.Run.AtomicBlock == null && ContributesFlowContent(segment.Run)) {
                            textBaseline = Math.Max(textBaseline, segment.Run.Style.Font.Size);
                            textDescent = Math.Max(textDescent, segment.Run.Style.LineHeight - segment.Run.Style.Font.Size);
                        }
                    }
                    height = Math.Max(height, textBaseline + textDescent);
                }
                return Math.Max(0.01D, height);
            }

            double ascent = 0D;
            double descent = 0D;
            for (int i = 0; i < Segments.Count; i++) {
                HtmlInlineRun run = Segments[i].Run;
                if (!ContributesFlowContent(run)) continue;
                if (run.AtomicBlock != null) {
                    double atomicBaseline = Math.Max(0D, run.AtomicBaseline ?? run.AtomicBlock.Height);
                    ascent = Math.Max(ascent, atomicBaseline);
                    descent = Math.Max(descent, run.AtomicBlock.Height - atomicBaseline);
                } else {
                    ascent = Math.Max(ascent, ResolveSharedTextAscent(run.Style));
                    descent = Math.Max(descent, Math.Max(0D, run.Style.LineHeight - ResolveSharedTextAscent(run.Style)));
                }
            }
            return Math.Max(0.01D, Math.Max(height, ascent + descent));
        }

        internal bool HasReplacedImage {
            get {
                foreach (InlineSegment segment in Segments) if (segment.Run.IsReplacedImage) return true;
                return false;
            }
        }

        /// <summary>Whether an image, form control or inline box on the line is placed by its own baseline.</summary>
        internal bool SharesAtomicBaseline {
            get {
                foreach (InlineSegment segment in Segments)
                    if (segment.Run.IsReplacedImage || segment.Run.AtomicBaseline.HasValue) return true;
                return false;
            }
        }

        // Without face metrics, text beside an image uses an estimated ascent. Text beside an inline box uses
        // the paint baseline that the text inside that box uses, so both estimates cancel out.
        private double ResolveSharedTextAscent(HtmlRenderBoxStyle style) => HasReplacedImage ? ResolveTextAscent(style) : style.Font.Size;

        private bool HasAtomicFlowContent {
            get {
                foreach (InlineSegment segment in Segments) {
                    if (segment.Run.AtomicBlock != null && !segment.Run.IsFlowMarker) return true;
                }
                return false;
            }
        }

        internal bool HasMixedTextSizes(HtmlRenderBoxStyle paragraphStyle) {
            foreach (InlineSegment segment in Segments) {
                if (segment.Run.AtomicBlock == null && ContributesFlowContent(segment.Run)
                    && Math.Abs(segment.Run.Style.Font.Size - paragraphStyle.Font.Size) > 0.000001D) return true;
            }
            return false;
        }

        internal bool HasShiftedText(HtmlRenderBoxStyle paragraphStyle) {
            foreach (InlineSegment segment in Segments) {
                if (ContributesFlowContent(segment.Run)
                    && Math.Abs(segment.Run.Style.BaselineOffset - paragraphStyle.BaselineOffset) > 0.000001D) return true;
            }
            return false;
        }

        internal double ResolveBaseline(HtmlRenderBoxStyle paragraphStyle) {
            if (!SharesAtomicBaseline) {
                // Positioned text in the shared drawing model paints its baseline
                // at Y + the source font size. Keep mixed-size text on that same
                // baseline, including the containing paragraph's line strut.
                double baseline = paragraphStyle.Font.Size;
                foreach (InlineSegment segment in Segments) {
                    if (segment.Run.AtomicBlock == null && ContributesFlowContent(segment.Run))
                        baseline = Math.Max(baseline, segment.Run.Style.Font.Size);
                }
                return baseline;
            }
            double ascent = ResolveSharedTextAscent(paragraphStyle);
            for (int i = 0; i < Segments.Count; i++) {
                HtmlInlineRun run = Segments[i].Run;
                if (!ContributesFlowContent(run)) continue;
                ascent = Math.Max(ascent, run.AtomicBlock == null
                    ? ResolveSharedTextAscent(run.Style)
                    : Math.Max(0D, run.AtomicBaseline ?? run.AtomicBlock.Height));
            }
            return ascent;
        }
    }

    private static double ResolveTextAscent(HtmlRenderBoxStyle style) {
        double effectiveSize = GetEffectiveTextFont(style).Size;
        double leading = Math.Max(0D, style.LineHeight - effectiveSize);
        return Math.Min(style.LineHeight, leading / 2D + effectiveSize * 0.8D);
    }

    private static OfficeFontInfo GetEffectiveTextFont(HtmlRenderBoxStyle style) =>
        Math.Abs(style.BaselineScale - 1D) < 0.000001D
            ? style.Font
            : style.Font.WithSize(style.Font.Size * style.BaselineScale);
}
