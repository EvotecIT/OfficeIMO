using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private const int DiagnosticGlyphCacheEntryLimit = 512;
        private const int DiagnosticGlyphCachePointLimit = 65536;

        /// <summary>Bounded outlines of one shared glyph-paint font, reused by every document that paints with it.</summary>
        /// <remarks>
        /// Glyph-paint fonts are library-owned programs shared through their font bytes, so their outlines are pure
        /// functions of glyph and size. Entries are never mutated; placement always works on a copy.
        /// </remarks>
        private sealed class SharedDiagnosticGlyphOutlines {
            internal readonly Dictionary<(int Glyph, double Size), (List<List<OfficePoint>> Contours, DiagnosticPaintBounds Bounds)> Entries = new();
            internal int PointCount;
        }

        // Keyed weakly by the shared font program, so outlines live exactly as long as the parsed font they describe.
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IOfficeBoundedFontProgram, SharedDiagnosticGlyphOutlines>
            SharedGlyphOutlines = new();

        /// <summary>Releases this writer's placement storage and its references to evicted fonts; shared outlines stay with their font program.</summary>
        private void ClearDiagnosticGlyphCache() {
            ClearDiagnosticGlyphWorkspace();
            _diagnosticGlyphOutlines?.Clear();
            _diagnosticGlyphOutlineFont = null;
            _diagnosticGlyphOutlineShared = null;
        }

        // This writer's view of the shared outlines. Paint inspection asks for the same few glyphs thousands of
        // times per document; answering repeats here avoids the shared table's lock on every glyph.
        private Dictionary<(IOfficeBoundedFontProgram Font, int Glyph, double Size), (List<List<OfficePoint>> Contours, DiagnosticPaintBounds Bounds)>?
            _diagnosticGlyphOutlines;
        private IOfficeBoundedFontProgram? _diagnosticGlyphOutlineFont;
        private SharedDiagnosticGlyphOutlines? _diagnosticGlyphOutlineShared;

        private (List<List<OfficePoint>> Contours, DiagnosticPaintBounds Bounds) GetDiagnosticGlyphOutline(
            IOfficeBoundedFontProgram font, int glyphId, double size) {
            var localKey = (font, glyphId, size);
            var local = _diagnosticGlyphOutlines ??= new(DiagnosticGlyphOutlineKeyComparer.Instance);
            if (local.TryGetValue(localKey, out var known)) return known;
            var outline = GetSharedDiagnosticGlyphOutline(font, glyphId, size);
            if (local.Count >= DiagnosticGlyphCacheEntryLimit) local.Clear();
            local[localKey] = outline;
            return outline;
        }

        private sealed class DiagnosticGlyphOutlineKeyComparer : IEqualityComparer<(IOfficeBoundedFontProgram Font, int Glyph, double Size)> {
            internal static readonly DiagnosticGlyphOutlineKeyComparer Instance = new();
            public bool Equals((IOfficeBoundedFontProgram Font, int Glyph, double Size) x, (IOfficeBoundedFontProgram Font, int Glyph, double Size) y) =>
                ReferenceEquals(x.Font, y.Font) && x.Glyph == y.Glyph && x.Size.Equals(y.Size);
            public int GetHashCode((IOfficeBoundedFontProgram Font, int Glyph, double Size) key) =>
                unchecked((System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(key.Font) * 397 ^ key.Glyph) * 397 ^ key.Size.GetHashCode());
        }

        private (List<List<OfficePoint>> Contours, DiagnosticPaintBounds Bounds) GetSharedDiagnosticGlyphOutline(
            IOfficeBoundedFontProgram font, int glyphId, double size) {
            SharedDiagnosticGlyphOutlines shared;
            if (ReferenceEquals(_diagnosticGlyphOutlineFont, font)) {
                shared = _diagnosticGlyphOutlineShared!;
            } else {
                shared = SharedGlyphOutlines.GetValue(font, static _ => new SharedDiagnosticGlyphOutlines());
                _diagnosticGlyphOutlineFont = font;
                _diagnosticGlyphOutlineShared = shared;
            }
            var key = (glyphId, size);
            lock (shared) {
                if (shared.Entries.TryGetValue(key, out var found)) return found;
            }
            var shaped = new OfficeTextShapingResult(new[] { new OfficeShapedGlyph(glyphId, "x", 0) });
            double ascent = ((IOfficeFontBaselineMetrics)font).BaselineOffset(size);
            List<List<OfficePoint>> contours = OfficeFontContours.Mutable(font.GetShapedTextContoursBounded("x", shaped, 0D, -ascent, size,
                DiagnosticGlyphCachePointLimit, cancellationToken));
            int points = 0;
            foreach (List<OfficePoint> contour in contours) points += contour.Count;
            var cached = (contours, MeasureDiagnosticPaintBounds(contours));
            lock (shared) {
                if (shared.Entries.TryGetValue(key, out var raced)) return raced;
                if (shared.Entries.Count >= DiagnosticGlyphCacheEntryLimit
                    || points > DiagnosticGlyphCachePointLimit - shared.PointCount) {
                    shared.Entries.Clear();
                    shared.PointCount = 0;
                }
                if (points <= DiagnosticGlyphCachePointLimit) {
                    shared.Entries.Add(key, cached);
                    shared.PointCount += points;
                }
            }
            return cached;
        }

        /// <summary>Reuses exact bounded outlines, borrowing placement storage only when paint still needs inspection.</summary>
        private List<List<OfficePoint>>? DiagnosticGlyphOutline(IOfficeBoundedFontProgram font, int glyphId, double size,
            GlyphPaintPlacement placement, Func<DiagnosticPaintBounds, bool>? contained) {
            cancellationToken.ThrowIfCancellationRequested();
            var cached = GetDiagnosticGlyphOutline(font, glyphId, size);
            // A glyph without outline points paints no ink, so no clip can remove any. Its inspection would
            // measure only the clips; they also bound every inked glyph of the run, which reports them.
            if (contained != null && HasNoOutlinePoints(cached.Contours)) return null;
            // These are actual bounded contour extrema, never an unverified glyf header box.
            // Positive unsheared placement is monotone on each axis, including the Y reflection.
            if (contained != null && font is OfficeTrueTypeFont && cached.Bounds.IsFinite
                && placement.Shear == 0D
                && placement.HorizontalScale > 0D && !double.IsInfinity(placement.HorizontalScale)) {
                OfficePoint first = placement.TransformPoint(new OfficePoint(cached.Bounds.Left, cached.Bounds.Bottom));
                OfficePoint second = placement.TransformPoint(new OfficePoint(cached.Bounds.Right, cached.Bounds.Top));
                // Synthetic bold adds a round-joined stroke along the placed outline. Every stroke vertex lies at
                // most half the stroke width from an outline point, so the outline extrema widened by that half
                // (with a margin far above rounding) enclose both the fill and the stroke.
                double widen = placement.SyntheticBold
                    ? ContentStreamBuilder.SyntheticBoldStrokeWidth(size) / 2D * (1D + 1E-9D) + 1E-9D : 0D;
                var bounds = new DiagnosticPaintBounds(first.X - widen, first.Y - widen, second.X + widen, second.Y + widen);
                if (bounds.IsFinite && contained(bounds)) return null;
            }
            return CopyDiagnosticGlyphForPlacement(cached.Contours);
        }

        // Glyphs whose exact outline encloses filled ink of at least this extent on both axes, per font and size.
        private const double DiagnosticGlyphInkMinimumExtent = 1E-3D;
        private Dictionary<(IOfficeBoundedFontProgram Font, int Glyph, double Size), bool>? _diagnosticGlyphInk;

        /// <summary>
        /// True when the glyph's own outline, measured exactly, paints ink of a clearly measurable extent. Placement only
        /// translates and scales it positively, so the placed glyph paints that ink too.
        /// </summary>
        private bool DiagnosticGlyphHasInk(IOfficeBoundedFontProgram font, int glyphId, double size) {
            var key = (font, glyphId, size);
            var known = _diagnosticGlyphInk ??= new(DiagnosticGlyphOutlineKeyComparer.Instance);
            if (known.TryGetValue(key, out bool inked)) return inked;
            var cached = GetDiagnosticGlyphOutline(font, glyphId, size);
            inked = false;
            if (!HasNoOutlinePoints(cached.Contours) && cached.Bounds.IsFinite) {
                var measured = OfficeRasterCanvas.MeasureNominalFilledContourBounds(cached.Contours, OfficeFillRule.NonZero,
                    cancellationToken: cancellationToken);
                inked = measured.IsMeasured && measured.HasInk
                    && measured.Right - measured.Left >= DiagnosticGlyphInkMinimumExtent
                    && measured.Bottom - measured.Top >= DiagnosticGlyphInkMinimumExtent;
            }
            if (known.Count >= DiagnosticGlyphCacheEntryLimit) known.Clear();
            known[key] = inked;
            return inked;
        }

        private static bool HasNoOutlinePoints(List<List<OfficePoint>> contours) {
            foreach (List<OfficePoint> contour in contours) if (contour.Count > 0) return false;
            return true;
        }
    }
}
