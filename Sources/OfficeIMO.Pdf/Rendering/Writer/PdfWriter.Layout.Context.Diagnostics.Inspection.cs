using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private PaintGlyphInspection? _paintGlyphInspection;

        /// <summary>
        /// The findings and clip bindings one paint inspection shares with its glyph callbacks. Holding them here,
        /// rather than in captured locals, keeps the inspection's other helpers free of per-paragraph closures.
        /// </summary>
        private sealed class PaintGlyphInspection {
            private readonly LayoutContext _context;
            private OfficeTransform _transform;
            private bool _clipsToFrame;
            private List<OfficeTextInkClip> _targetClips = new();

            internal PaintGlyphInspection(LayoutContext context) {
                _context = context;
                ContainsGlyphCallback = ContainsGlyph;
                ProveGlyphLossCallback = ProveGlyphLoss;
            }

            internal Func<DiagnosticPaintBounds, bool> ContainsGlyphCallback { get; }
            internal Func<DiagnosticPaintBounds, IOfficeBoundedFontProgram, int, double, bool> ProveGlyphLossCallback { get; }

            internal bool Clipped { get; set; }
            internal bool Overflow { get; set; }
            internal bool OuterClipped { get; set; }
            internal bool OutsidePage { get; set; }
            internal bool Summarizing { get; set; }
            internal DiagnosticRectangleBounds SourceBounds { get; set; }
            internal DiagnosticRectangleBounds AdmittedBounds { get; set; }
            // These values have exactly the lifetime and clip bindings of the current line.
            internal bool PositiveDiagonal { get; set; }
            internal DiagnosticGlyphClipBounds GlyphClipBounds { get; set; }

            internal void Begin(OfficeTransform transform, bool clipsToFrame, List<OfficeTextInkClip> targetClips) {
                _transform = transform;
                _clipsToFrame = clipsToFrame;
                _targetClips = targetClips;
                Clipped = Overflow = OuterClipped = OutsidePage = Summarizing = PositiveDiagonal = false;
                SourceBounds = AdmittedBounds = default;
                GlyphClipBounds = default;
            }

            private bool ContainsGlyph(DiagnosticPaintBounds bounds) {
                _context.cancellationToken.ThrowIfCancellationRequested();
                // Keep the original staged floating-point operations. A positive diagonal
                // page transform preserves coordinate extrema without a rounding tolerance.
                if (!bounds.IsFinite || !PositiveDiagonal) return false;
                OfficePoint first = _transform.TransformPoint(new OfficePoint(bounds.Left, bounds.Top));
                OfficePoint second = _transform.TransformPoint(new OfficePoint(bounds.Right, bounds.Bottom));
                var pageBounds = new DiagnosticPaintBounds(first.X, first.Y, second.X, second.Y);
                if (!pageBounds.IsFinite) return false;
                // Paint can only add a finding that is not proven yet, so a glyph inside every clip whose
                // finding is still open changes nothing: the frame (with any second clip) until clipping or
                // overflow is proven, the enclosing target clips until their loss is proven, and the page
                // until paint outside it is proven. Source clips never produce a finding.
                // A summarized cell also skips a glyph wholly outside the clips that admit its ink: none of it is
                // admitted, so the frame and page cannot remove any, and paint outside the source clips cannot be
                // lost to the enclosing target clips.
                DiagnosticGlyphClipBounds clipBounds = GlyphClipBounds;
                bool unadmitted = Summarizing && AdmittedBounds.Excludes(pageBounds);
                if (!(_clipsToFrame ? Clipped : Overflow) && !clipBounds.Frame.Encloses(pageBounds) && !unadmitted) return false;
                if (!OuterClipped && _targetClips.Count > 0 && !clipBounds.Target.Encloses(pageBounds)
                    && !(Summarizing && SourceBounds.Excludes(pageBounds))) return false;
                return OutsidePage || clipBounds.Page.Encloses(pageBounds) || unadmitted;
            }

            // Called with the exact outline extrema of a glyph. A glyph wholly beyond the frame (or the enclosing
            // target clips) and wholly inside the clips that admit it loses ink there for certain, provided it has
            // ink, which is confirmed only for a glyph that would prove a finding. Returns true once nothing
            // further can be proven this way.
            private bool ProveGlyphLoss(DiagnosticPaintBounds bounds, IOfficeBoundedFontProgram font, int glyphId, double size) {
                OfficePoint first = _transform.TransformPoint(new OfficePoint(bounds.Left, bounds.Top));
                OfficePoint second = _transform.TransformPoint(new OfficePoint(bounds.Right, bounds.Bottom));
                var glyph = new DiagnosticPaintBounds(first.X, first.Y, second.X, second.Y);
                if (!glyph.IsFinite) return false;
                DiagnosticGlyphClipBounds clipBounds = GlyphClipBounds;
                bool frameLoss = !(_clipsToFrame ? Clipped : Overflow) && clipBounds.Frame.IsFinite
                    && DiagnosticRectangleBounds.Apart(glyph, clipBounds.Frame) && AdmittedBounds.Encloses(glyph);
                bool outerLoss = !OuterClipped && _targetClips.Count > 0 && clipBounds.Target.IsFinite
                    && DiagnosticRectangleBounds.Apart(glyph, clipBounds.Target) && SourceBounds.Encloses(glyph);
                if ((frameLoss || outerLoss) && _context.DiagnosticGlyphHasInk(font, glyphId, size)) {
                    if (frameLoss && _clipsToFrame) Clipped = true;
                    else if (frameLoss) Overflow = true;
                    if (outerLoss) OuterClipped = true;
                }
                return (_clipsToFrame ? Clipped : Overflow) && (OuterClipped || _targetClips.Count == 0);
            }
        }
    }
}
