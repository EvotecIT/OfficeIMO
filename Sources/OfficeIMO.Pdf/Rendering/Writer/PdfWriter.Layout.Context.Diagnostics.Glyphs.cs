using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Uses the selected PDF glyphs and PDF-unit positioning, never a separately shaped text approximation.</summary>
        /// <remarks>Callers enumerate immediately and consume each glyph before advancing; embedded outlines use the writer's borrowed placement workspace.</remarks>
        private IEnumerable<(List<List<OfficePoint>> Contours, bool NominalBounds)> DiagnosticGlyphContours(RichSeg segment, string text, double x, double baseline,
            Func<DiagnosticPaintBounds, bool>? contained = null, PdfTextShowCommand? paintCommand = null) {
            if (IsSegmentInkContained(segment, text, x, baseline, contained, paintCommand)) return Array.Empty<(List<List<OfficePoint>> Contours, bool NominalBounds)>();
            return WalkDiagnosticGlyphContours(segment, text, x, baseline, DiagnosticTextOptions, paintCommand ?? DiagnosticTextCommand(segment, text), contained);
        }

        /// <summary>
        /// Tells whether the text paints no outline or <paramref name="contained"/> accepts the extents of all its ink, so
        /// that neither the glyph walk nor the search for a lost glyph can find anything.
        /// </summary>
        private bool IsSegmentInkContained(RichSeg segment, string text, double x, double baseline,
            Func<DiagnosticPaintBounds, bool>? contained, PdfTextShowCommand? paintCommand) {
            if (string.IsNullOrWhiteSpace(text)) return true;
            if (contained == null) return false;
            if (paintCommand == null && !(text == segment.Text && segment.KerningCommand != null) && GetPlainSegmentText(segment, text) is { } plain &&
                TryMeasureSegmentGlyphInk(segment, text, x, baseline, null, plain, out bool plainInked, out DiagnosticPaintBounds plainBounds))
                return !plainInked || contained(plainBounds);
            // A word's ink extents relative to its origin repeat wherever the same word is painted the same way.
            // The remembered extents, widened by a margin far above rounding, prove containment only where the exact
            // extents would; anything else takes the exact route below.
            SegmentInkKey? inkKey = null;
            if (paintCommand == null && !(text == segment.Text && segment.KerningCommand != null)) {
                SegmentInkKey key = new(text, segment);
                if (TryGetSegmentInk(key, out SegmentInk ink)) {
                    if (!ink.Inked || contained(new DiagnosticPaintBounds(x + ink.Left - SegmentInkMargin, baseline + ink.Top - SegmentInkMargin,
                            x + ink.Right + SegmentInkMargin, baseline + ink.Bottom + SegmentInkMargin)))
                        return true;
                } else inkKey = key;
            }
            PdfTextShowCommand command = paintCommand ?? DiagnosticTextCommand(segment, text);
            if (TryMeasureSegmentGlyphInk(segment, text, x, baseline, command, null, out bool inked, out DiagnosticPaintBounds inkBounds)) {
                if (inkKey.HasValue) RememberSegmentInk(inkKey.Value, inked
                    ? new SegmentInk(true, inkBounds.Left - x, inkBounds.Top - baseline, inkBounds.Right - x, inkBounds.Bottom - baseline)
                    : default);
                return !inked || contained(inkBounds);
            }
            return false;
        }

        /// <summary>The plain-text tables of the font that paints a segment, when they shape its text.</summary>
        private PdfPlainText? GetPlainSegmentText(RichSeg segment, string text) {
            if (segment.PreservesPaintedGlyphs || segment.TextDirection is not (OfficeTextDirection.Auto or OfficeTextDirection.LeftToRight) ||
                !UsesPlainText(currentOpts, segment.FeatureSettings)) return null;
            return GetSegmentTrueTypeFont(segment, currentOpts)?.GetPlainText(currentOpts.TextShapingModeSnapshot) is { } plain && plain.TryMeasure(text, out _) ? plain : null;
        }

        // Kept apart so a segment proven contained allocates no outline callback.
        private IEnumerable<(List<List<OfficePoint>> Contours, bool NominalBounds)> WalkDiagnosticGlyphContours(RichSeg segment, string text,
            double x, double baseline, PdfCreateOptions encodingOptions, PdfTextShowCommand command, Func<DiagnosticPaintBounds, bool>? contained) {
            List<List<OfficePoint>>? ResolveOutline(IOfficeBoundedFontProgram font, int glyph, double size, GlyphPaintPlacement placement) =>
                DiagnosticGlyphOutline(font, glyph, size, placement, contained);
            return EnumerateGlyphPaintContours(segment, text, x, baseline, currentOpts,
                _diagnosticFonts, encodingOptions, command, cancellationToken: cancellationToken,
                glyphOutline: ResolveOutline, fontCacheCleared: DiagnosticGlyphCacheCleared, nominalContained: contained);
        }

        private Action? _diagnosticGlyphCacheCleared;
        private Action DiagnosticGlyphCacheCleared => _diagnosticGlyphCacheCleared ??= ClearDiagnosticGlyphCache;

        /// <summary>
        /// Measures for a whole segment what <see cref="DiagnosticGlyphOutline"/> checks glyph by glyph: the union of
        /// every inked glyph's placed outline extrema, placing each glyph exactly as the glyph walk does. The clip
        /// test maps both axes with positive scales, so the union passes exactly when every glyph would pass. Returns
        /// false when a glyph the per-glyph route would not settle by its extrema leaves the caller to walk the glyphs.
        /// </summary>
        /// <remarks>The glyphs come from the paint command, or from <paramref name="plain"/> for text its tables shape.</remarks>
        private bool TryMeasureSegmentGlyphInk(RichSeg segment, string text, double x, double baseline,
            PdfTextShowCommand? command, PdfPlainText? plain, out bool inked, out DiagnosticPaintBounds inkBounds) {
            inked = false;
            inkBounds = default;
            text = WithoutOptionalBreaks(text);
            IOfficeBoundedFontProgram? outline = GetGlyphPaintFont(segment, currentOpts, _diagnosticFonts, DiagnosticGlyphCacheCleared);
            if (outline is not OfficeTrueTypeFont) return false;
            double size = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
            double scale = segment.HorizontalTextScaling / 100D;
            if (!(scale > 0D) || double.IsInfinity(scale)) return false;
            var advances = command == null ? default : new RichGlyphAdvanceReader(segment, text, command, currentOpts);
            var glyphs = command?.VisualGlyphs;
            string hex = command != null && glyphs == null ? command.GlyphHex : string.Empty;
            int count = plain != null ? text.Length : glyphs?.Count ?? hex.Length / 4;
            bool stylesResolved = false, syntheticBold = false;
            double widen = 0D, cursor = 0D;
            double left = double.PositiveInfinity, top = double.PositiveInfinity;
            double right = double.NegativeInfinity, bottom = double.NegativeInfinity;
            for (int index = 0; index < count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                int glyphId = plain != null ? plain.GetGlyph(text[index]) : glyphs != null ? glyphs[index].GlyphId : GetGlyphPaintId(hex, index * 4);
                if (glyphId > 0) {
                    if (!stylesResolved) {
                        // A sheared placement is not monotone in x, so its glyphs keep the outline walk.
                        if (currentOpts.NeedsSyntheticOblique(segment.Font, segment.NamedFont)) return false;
                        syntheticBold = currentOpts.NeedsSyntheticBold(segment.Font, segment.NamedFont);
                        widen = syntheticBold ? ContentStreamBuilder.SyntheticBoldStrokeWidth(size) / 2D * (1D + 1E-9D) + 1E-9D : 0D;
                        stylesResolved = true;
                    }
                    double offsetX = glyphs != null ? glyphs[index].OffsetX1000 * size / 1000D : 0D;
                    double offsetY = glyphs != null ? glyphs[index].OffsetY1000 * size / 1000D : 0D;
                    var placement = new GlyphPaintPlacement(x + cursor, baseline, offsetX, offsetY, scale, 0D, syntheticBold);
                    var cached = GetDiagnosticGlyphOutline(outline, glyphId, size);
                    if (!HasNoOutlinePoints(cached.Contours)) {
                        if (!cached.Bounds.IsFinite) return false;
                        OfficePoint first = placement.TransformPoint(new OfficePoint(cached.Bounds.Left, cached.Bounds.Bottom));
                        OfficePoint second = placement.TransformPoint(new OfficePoint(cached.Bounds.Right, cached.Bounds.Top));
                        var bounds = new DiagnosticPaintBounds(first.X - widen, first.Y - widen, second.X + widen, second.Y + widen);
                        if (!bounds.IsFinite) return false;
                        left = Math.Min(left, bounds.Left);
                        top = Math.Min(top, bounds.Top);
                        right = Math.Max(right, bounds.Right);
                        bottom = Math.Max(bottom, bounds.Bottom);
                        inked = true;
                    }
                }
                cursor += plain != null ? ScalePlainGlyphAdvance(segment, plain.GetAdvance(text, index)) : advances.Get(index);
            }
            if (inked) inkBounds = new DiagnosticPaintBounds(left, top, right, bottom);
            return true;
        }

        /// <summary>
        /// Places each glyph of a segment as the glyph walk does and passes its exact outline extrema, font, glyph
        /// and size to <paramref name="prove"/> until it returns true. Synthetic styles
        /// and sheared placement are left to the glyph walk.
        /// </summary>
        private void ProveSegmentGlyphLoss(RichSeg segment, string text, double x, double baseline,
            Func<DiagnosticPaintBounds, IOfficeBoundedFontProgram, int, double, bool> prove, PdfTextShowCommand? paintCommand = null) {
            if (string.IsNullOrWhiteSpace(text)) return;
            PdfTextShowCommand command = paintCommand ?? DiagnosticTextCommand(segment, text);
            text = WithoutOptionalBreaks(text);
            IOfficeBoundedFontProgram? outline = GetGlyphPaintFont(segment, currentOpts, _diagnosticFonts, DiagnosticGlyphCacheCleared);
            if (outline is not OfficeTrueTypeFont) return;
            if (currentOpts.NeedsSyntheticOblique(segment.Font, segment.NamedFont) || currentOpts.NeedsSyntheticBold(segment.Font, segment.NamedFont)) return;
            double size = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
            double scale = segment.HorizontalTextScaling / 100D;
            if (!(scale > 0D) || double.IsInfinity(scale)) return;
            var advances = new RichGlyphAdvanceReader(segment, text, command, currentOpts);
            var glyphs = command.VisualGlyphs;
            string hex = command.GlyphHex;
            int count = glyphs?.Count ?? hex.Length / 4;
            double cursor = 0D;
            for (int index = 0; index < count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                int glyphId = glyphs != null ? glyphs[index].GlyphId : GetGlyphPaintId(hex, index * 4);
                if (glyphId > 0) {
                    var cached = GetDiagnosticGlyphOutline(outline, glyphId, size);
                    if (HasNoOutlinePoints(cached.Contours) || !cached.Bounds.IsFinite) { cursor += advances.Get(index); continue; }
                    double offsetX = glyphs != null ? glyphs[index].OffsetX1000 * size / 1000D : 0D;
                    double offsetY = glyphs != null ? glyphs[index].OffsetY1000 * size / 1000D : 0D;
                    var placement = new GlyphPaintPlacement(x + cursor, baseline, offsetX, offsetY, scale, 0D, false);
                    OfficePoint first = placement.TransformPoint(new OfficePoint(cached.Bounds.Left, cached.Bounds.Bottom));
                    OfficePoint second = placement.TransformPoint(new OfficePoint(cached.Bounds.Right, cached.Bounds.Top));
                    var bounds = new DiagnosticPaintBounds(first.X, first.Y, second.X, second.Y);
                    if (bounds.IsFinite && prove(bounds, outline, glyphId, size)) return;
                }
                cursor += advances.Get(index);
            }
        }

        // Wider than the rounding of adding an origin to remembered offsets by many orders of magnitude, and far
        // below anything visible, so remembered extents never pass a clip test the exact extents would fail.
        private const double SegmentInkMargin = 1E-6D;
        // Sized so neither generation's arrays reach the large object heap.
        private const int SegmentInkLimit = 512;
        private readonly PdfRecentEntryCache<SegmentInkKey, SegmentInk> _segmentInk = new(SegmentInkLimit);
        private PdfCreateOptions? _segmentInkOptions;

        /// <summary>A segment's inked extents relative to its origin and baseline; not inked when it paints no outline.</summary>
        private readonly struct SegmentInk {
            internal SegmentInk(bool inked, double left, double top, double right, double bottom) {
                Inked = inked;
                Left = left;
                Top = top;
                Right = right;
                Bottom = bottom;
            }

            internal bool Inked { get; }
            internal double Left { get; }
            internal double Top { get; }
            internal double Right { get; }
            internal double Bottom { get; }
        }

        /// <summary>Everything besides the origin that decides a segment's inspected command, glyph outlines and advances.</summary>
        private readonly struct SegmentInkKey : IEquatable<SegmentInkKey> {
            private readonly string _text;
            private readonly PdfStandardFont _font;
            private readonly PdfNamedFontFace? _namedFont;
            private readonly OfficeTextFeatureSettings _features;
            private readonly OfficeTextDirection _direction;
            private readonly double _metricScale;
            private readonly bool _preservesPaintedGlyphs;
            private readonly double _fontSize;
            private readonly OfficeTextBaseline _baseline;
            private readonly double _horizontalScaling;
            private readonly double _characterSpacing;

            internal SegmentInkKey(string text, RichSeg segment) {
                _text = text;
                _font = segment.Font;
                _namedFont = segment.NamedFont;
                _features = segment.FeatureSettings;
                _direction = segment.TextDirection;
                _metricScale = segment.FontMetricScale;
                _preservesPaintedGlyphs = segment.PreservesPaintedGlyphs;
                _fontSize = segment.FontSize;
                _baseline = segment.Baseline;
                _horizontalScaling = segment.HorizontalTextScaling;
                _characterSpacing = segment.CharacterSpacing;
            }

            public bool Equals(SegmentInkKey other) =>
                _font == other._font && _direction == other._direction && _baseline == other._baseline &&
                _preservesPaintedGlyphs == other._preservesPaintedGlyphs && _fontSize.Equals(other._fontSize) &&
                _metricScale.Equals(other._metricScale) && _horizontalScaling.Equals(other._horizontalScaling) &&
                _characterSpacing.Equals(other._characterSpacing) && Nullable.Equals(_namedFont, other._namedFont) &&
                string.Equals(_text, other._text, StringComparison.Ordinal) && Equals(_features, other._features);

            public override bool Equals(object? obj) => obj is SegmentInkKey other && Equals(other);

            public override int GetHashCode() {
                unchecked {
                    int hash = StringComparer.Ordinal.GetHashCode(_text);
                    hash = hash * 31 + (int)_font;
                    hash = hash * 31 + _fontSize.GetHashCode();
                    return hash * 31 + (_namedFont?.GetHashCode() ?? 0);
                }
            }
        }

        private bool TryGetSegmentInk(in SegmentInkKey key, out SegmentInk ink) {
            // Like the inspected commands, the extents hold while the fonts and shaping settings encode text alike.
            if (_segmentInkOptions == null || !EncodesTextAlike(_segmentInkOptions, currentOpts)) {
                _segmentInk.Clear();
                _segmentInkOptions = currentOpts;
            }
            return _segmentInk.TryGetValue(key, out ink);
        }

        private void RememberSegmentInk(in SegmentInkKey key, SegmentInk ink) {
            _segmentInk.Set(key, ink);
        }

        // Sized so neither generation's arrays reach the large object heap.
        private const int DiagnosticTextCommandLimit = 512;
        private readonly PdfRecentEntryCache<(string Text, PdfStandardFont Font, PdfNamedFontFace? NamedFont, OfficeTextFeatureSettings Features,
            OfficeTextDirection Direction, double MetricScale, bool PreservesPaintedGlyphs), PdfTextShowCommand> _diagnosticTextCommands = new(DiagnosticTextCommandLimit);
        private PdfCreateOptions? _diagnosticTextCommandOptions;

        /// <summary>
        /// Encodes inspected text with a measurement snapshot once per distinct run. Encoding with a
        /// snapshot has no effect on the output document, so equal inputs give an equal command.
        /// </summary>
        private PdfTextShowCommand DiagnosticTextCommand(RichSeg segment, string text) {
            if (text == segment.Text && segment.KerningCommand != null) return segment.KerningCommand;
            PdfCreateOptions options = DiagnosticTextOptions;
            if (_diagnosticTextCommandOptions == null || !EncodesTextAlike(_diagnosticTextCommandOptions, options)) {
                _diagnosticTextCommands.Clear();
                _diagnosticTextCommandOptions = options;
            }
            var key = (text, segment.Font, segment.NamedFont, segment.FeatureSettings, segment.TextDirection,
                segment.FontMetricScale, segment.PreservesPaintedGlyphs);
            if (!_diagnosticTextCommands.TryGetValue(key, out PdfTextShowCommand? command)) {
                command = EncodeTextShowCommand(text, segment.Font, segment.NamedFont, options, segment.FeatureSettings,
                    segment.TextDirection, segment.FontMetricScale, preservesPaintedGlyphs: segment.PreservesPaintedGlyphs);
                _diagnosticTextCommands.Set(key, command);
            }
            return command;
        }

        // Pages and frames get their own options; a snapshot with the same fonts and shaping settings encodes text the same way.
        private static bool EncodesTextAlike(PdfCreateOptions cached, PdfCreateOptions current) =>
            ReferenceEquals(cached, current)
            || cached.HasSameMeasurementFonts(current)
            && cached.TextShapingModeSnapshot == current.TextShapingModeSnapshot
            && ReferenceEquals(cached.TextShapingProviderSnapshot, current.TextShapingProviderSnapshot)
            && string.Equals(cached.EffectiveTextShapingLanguage, current.EffectiveTextShapingLanguage, StringComparison.Ordinal)
            && cached.UseFontUnitTextLayout == current.UseFontUnitTextLayout
            && ReferenceEquals(cached.DefaultTextFeatureSettings, current.DefaultTextFeatureSettings);

        private IEnumerable<List<List<OfficePoint>>> DiagnosticDecorationContours(double left, double right, double y, OfficeTextDecorationStyle style) {
            const double thickness = .5D;
            if (style == OfficeTextDecorationStyle.Double) {
                double separation = Math.Max(thickness * 1.8D, .8D);
                foreach (var part in DiagnosticDecorationContours(left, right, y - separation / 2D, OfficeTextDecorationStyle.Single)) yield return part;
                foreach (var part in DiagnosticDecorationContours(left, right, y + separation / 2D, OfficeTextDecorationStyle.Single)) yield return part;
                yield break;
            }
            var points = new List<OfficePoint> { new(left, y) };
            if (style == OfficeTextDecorationStyle.Wavy) {
                double step = WavyDecorationStep(thickness), amplitude = WavyDecorationAmplitude(thickness);
                bool raised = true;
                for (double cursor = left; cursor < right;) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (points.Count >= 65536 || cursor + step <= cursor) throw new NotSupportedException("Decoration paint exceeds its bounded contour inspection limit.");
                    cursor = Math.Min(right, cursor + step);
                    points.Add(new OfficePoint(cursor, y + (raised ? amplitude : -amplitude))); raised = !raised;
                }
            } else points.Add(new OfficePoint(right, y));
            double[]? dash = style == OfficeTextDecorationStyle.Dashed ? new[] { 2.5D, 1.5D }
                : style == OfficeTextDecorationStyle.Dotted ? new[] { .5D, 1.5D } : null;
            var contours = new[] { new OfficeFlattenedPathContour(points, false) };
            yield return OfficeStrokeGeometry.Create(contours, thickness,
                style == OfficeTextDecorationStyle.Dotted ? OfficeStrokeLineCap.Round : OfficeStrokeLineCap.Butt,
                style == OfficeTextDecorationStyle.Wavy ? OfficeStrokeLineJoin.Round : OfficeStrokeLineJoin.Miter,
                10D, dash, 0D, 4D, double.NegativeInfinity, double.NegativeInfinity, double.PositiveInfinity, double.PositiveInfinity, cancellationToken);
        }
    }
}
