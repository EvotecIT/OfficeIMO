using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    private static readonly string[] BasicLatinGlyphStrings = Enumerable.Range(' ', '~' - ' ' + 1)
        .Select(static character => ((char)character).ToString()).ToArray();

    private static void AddTextSpan(OfficeDrawing drawing, double pageHeight, PdfTextSpan span, PageContentBudget pageContentBudget,
        System.Threading.CancellationToken cancellationToken = default) =>
        AddTextSpanCore(drawing, pageHeight, span, pageContentBudget, null, cancellationToken);

    private static void AddTextSpanCore(OfficeDrawing drawing, double pageHeight, PdfTextSpan span, PageContentBudget pageContentBudget,
        (double Left, double Top, double Right, double Bottom)? measuredPaint, System.Threading.CancellationToken cancellationToken) {
        if (string.IsNullOrEmpty(span.Text) || !span.IsVisible || span.Color is { A: 0 }) {
            return;
        }
        // A zero or non-finite font size (for example "0 Tf") paints no glyphs.
        if (span.FontSize == 0D || double.IsNaN(span.FontSize) || double.IsInfinity(span.FontSize)) {
            return;
        }
        if (span.ClipPath.HasValue) {
            var sourceClip = span.ClipPath.Value;
            if (sourceClip.Width <= 0D || sourceClip.Height <= 0D) return;
            if ((sourceClip.IsRectangle || sourceClip.ToOfficeClipPath(sourceClip.X, sourceClip.Y) != null) &&
                (!TryFitClipToDrawing(sourceClip, drawing.Width, drawing.Height, out var fittedClip) ||
                 fittedClip.Width <= 0D || fittedClip.Height <= 0D)) return;
        }

        double[]? substituteAdvances = measuredPaint == null ? GetSubstituteAdvances(drawing, span, pageContentBudget) : null;
        if (substituteAdvances != null && span.CanScaleAggregateAdvance && span.DrawingFontFamily == null &&
            CanExpandSpacedText(span, substituteAdvances, pageContentBudget, cancellationToken, out double direction) && direction > 0D) {
            AddPlacedTextSpan(drawing, pageHeight, span, pageContentBudget, substituteAdvances, cancellationToken);
            return;
        }
        if ((!span.CanScaleAggregateAdvance || substituteAdvances != null) &&
            TryAddSpacedText(drawing, pageHeight, span, pageContentBudget, substituteAdvances, cancellationToken)) {
            return;
        }

        AddWholeTextSpan(drawing, pageHeight, span, pageContentBudget, measuredPaint);
    }

    // The run stays one element, so its text can be searched and selected, and carries the position of every character.
    private static void AddPlacedTextSpan(OfficeDrawing drawing, double pageHeight, PdfTextSpan span, PageContentBudget pageContentBudget,
        double[] widths, System.Threading.CancellationToken cancellationToken) {
        var placements = new (double Offset, double Width)[widths.Length];
        double offset = 0D;
        pageContentBudget.ChargePositionedTextWorkCharacters(widths.Length);
        for (int index = 0; index < widths.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            placements[index] = (offset, widths[index]);
            offset += span.CharacterAdvances![index];
        }
        int count = drawing.Elements.Count;
        AddWholeTextSpan(drawing, pageHeight, span, pageContentBudget, null);
        if (drawing.Elements.Count > count) drawing.SetLastTextCharacterPlacements(placements);
    }

    private static void AddWholeTextSpan(OfficeDrawing drawing, double pageHeight, PdfTextSpan span, PageContentBudget pageContentBudget,
        (double Left, double Top, double Right, double Bottom)? measuredPaint) {
        if (TryGetAffineTextLinearTransform(span, out OfficeTransform affineText)) {
            AddAffineTextSpan(drawing, pageHeight, span, affineText, measuredPaint, pageContentBudget);
            return;
        }

        var frame = GetTextFrame(pageHeight, span.X, span.Y, span.FontSize, span.Text.Length, span.Advance);
        double height = frame.Height;
        double width = frame.Width;
        double rawX = frame.X;
        double rawY = frame.Y;
        // Paint bounds describe resolved positioned runs. Whole-run fallback
        // uses a different layout contract and retains its existing frame handling.
        bool transformed = HasReflectedTextMatrix(span) || span.RotationDegrees % 360D != 0D;
        bool positionedText = measuredPaint.HasValue || (span.Text.Length == 1 || transformed) && TryGetSafePositionedAdvance(span, out _);
        var paint = measuredPaint ?? (positionedText
            ? GetTextPaintBounds(drawing, span, frame, pageHeight - span.Y, pageContentBudget)
            : (Left: rawX, Top: rawY, Right: rawX + width, Bottom: rawY + height));
        if (!HasVisibleOverlap(paint.Left, paint.Top, paint.Right - paint.Left, paint.Bottom - paint.Top, drawing.Width, drawing.Height)) {
            return;
        }

        if (TryAddClippedTextSpan(drawing, span, rawX, rawY, width, height, pageHeight - span.Y,
            span.ClipPath ?? PdfPageClipPath.Rectangle(0D, 0D, drawing.Width, drawing.Height), paint)) return;

        double x = rawX;
        double y = rawY;
        double baselineY = pageHeight - span.Y;
        if (!positionedText) {
            x = Clamp(rawX, 0D, drawing.Width);
            y = Clamp(rawY, 0D, drawing.Height);
            baselineY = Clamp(baselineY, 0D, drawing.Height);
            width = Math.Max(1D, Math.Min(rawX + width, drawing.Width) - x);
            height = Math.Max(1D, Math.Min(rawY + height, drawing.Height) - y);
        }
        // An unsupported source clip still needs page clipping. Preserve the raw
        // origin and rotation center; clamping either moves visible glyph ink.
        if (span.ClipPath.HasValue && TryAddClippedTextSpan(drawing, span, x, y, width, height, baselineY,
            PdfPageClipPath.Rectangle(0D, 0D, drawing.Width, drawing.Height), paint)) return;

        if (TryGetSafePositionedAdvance(span, out double textAdvance)) {
            drawing.AddPositionedText(
                span.Text,
                x,
                y,
                width,
                height,
                GetTextFrameTransform(span, x, baselineY),
                ToOfficeFontInfo(span.BaseFont, span.FontSize, span.DrawingFontFamily, span.Bold, span.Italic),
                span.Color ?? OfficeColor.Black,
                textAdvanceWidth: textAdvance);
        } else {
            drawing.AddText(
                span.Text,
                x,
                y,
                width,
                height,
                ToOfficeFontInfo(span.BaseFont, span.FontSize, span.DrawingFontFamily, span.Bold, span.Italic),
                span.Color ?? OfficeColor.Black,
                rotationDegrees: -span.RotationDegrees,
                rotationCenterX: x,
                rotationCenterY: baselineY,
                wrapText: false, flipVertical: HasReflectedTextMatrix(span));
        }
        MarkPaintedGlyphs(drawing, span);
    }

    private static bool TryAddClippedTextSpan(OfficeDrawing drawing, PdfTextSpan span, double x, double y, double width, double height, double baselineY, PdfPageClipPath? overrideClipPath = null,
        (double Left, double Top, double Right, double Bottom)? paintBounds = null) {
        PdfPageClipPath? activeClipPath = overrideClipPath ?? span.ClipPath;
        if (!activeClipPath.HasValue) {
            return false;
        }

        PdfPageClipPath clip = activeClipPath.Value;
        if (clip.Width <= 0D || clip.Height <= 0D) {
            return true;
        }

        OfficeClipPath? officeClipPath = clip.ToOfficeClipPath(clip.X, clip.Y);
        if (officeClipPath == null) {
            return false;
        }

        double clipRight = clip.X + clip.Width;
        double clipBottom = clip.Y + clip.Height;
        var paint = paintBounds ?? (x, y, x + width, y + height);
        if (clip.IsRectangle && paint.Item1 >= clip.X && paint.Item2 >= clip.Y && paint.Item3 <= clipRight && paint.Item4 <= clipBottom &&
            x >= 0D && y >= 0D && x + width <= drawing.Width && y + height <= drawing.Height) {
            return false;
        }

        if (paint.Item3 <= clip.X || paint.Item4 <= clip.Y || paint.Item1 >= clipRight || paint.Item2 >= clipBottom) {
            return true;
        }

        double localX = x - clip.X;
        double localY = y - clip.Y;
        if (clip.X < 0D ||
            clip.Y < 0D ||
            clipRight > drawing.Width ||
            clipBottom > drawing.Height) {
            if (!TryFitClipToDrawing(clip, drawing.Width, drawing.Height, out PdfPageClipPath drawingClip)) {
                return true;
            }

            clip = drawingClip;
            if (clip.Width <= 0D || clip.Height <= 0D) return true;
            officeClipPath = clip.ToOfficeClipPath(clip.X, clip.Y);
            if (officeClipPath == null) {
                return false;
            }

            localX = x - clip.X;
            localY = y - clip.Y;
        }

        double textWidth = Math.Max(1D, width);
        double textHeight = Math.Max(1D, height);
        if (TryGetSafePositionedAdvance(span, out double textAdvance)) {
            drawing.AddClippedPositionedText(
                span.Text,
                x,
                y,
                textWidth,
                textHeight,
                clip.X,
                clip.Y,
                officeClipPath,
                GetTextFrameTransform(span, x, baselineY),
                ToOfficeFontInfo(span.BaseFont, span.FontSize, span.DrawingFontFamily, span.Bold, span.Italic),
                span.Color ?? OfficeColor.Black,
                textAdvanceWidth: textAdvance);
        } else {
            drawing.AddClippedText(
                span.Text,
                x,
                y,
                textWidth,
                textHeight,
                clip.X,
                clip.Y,
                officeClipPath,
                ToOfficeFontInfo(span.BaseFont, span.FontSize, span.DrawingFontFamily, span.Bold, span.Italic),
                span.Color ?? OfficeColor.Black,
                rotationDegrees: -span.RotationDegrees,
                rotationCenterX: x,
                rotationCenterY: baselineY,
                wrapText: false, flipVertical: HasReflectedTextMatrix(span));
        }
        MarkPaintedGlyphs(drawing, span);
        return true;
    }

    private static bool TryGetSafePositionedAdvance(PdfTextSpan span, out double advance) {
        advance = span.Advance;
        return span.CanScaleAggregateAdvance && advance > 0D && !double.IsNaN(advance) && !double.IsInfinity(advance);
    }

    // A font that is not in the file is drawn with a similar one. When the widths of that font differ from the
    // declared ones, stretching the whole run would move every glyph, so each is placed on its own: at its natural
    // width when it is narrower than declared, condensed when it is wider. An embedded font can disagree as well, when
    // several codes with different widths select one glyph; its glyphs keep their own shape. Returns null when the run can stay whole.
    private static double[]? GetSubstituteAdvances(OfficeDrawing drawing, PdfTextSpan span, PageContentBudget pageContentBudget) {
        if (span.IsType3Font || span.HasActualText || span.GlyphPaintedAdvances is not { Count: > 0 } declared ||
            span.GlyphCharacterLengths?.Count != span.Text.Length || declared.Count != span.Text.Length) return null;
        OfficeFontInfo font = ToOfficeFontInfo(span.BaseFont, span.FontSize, span.DrawingFontFamily, span.Bold, span.Italic);
        bool embedded = span.DrawingFontFamily != null;
        if (!(font.Size > 0D)) return null;
        span.GetTextToPageScales(out double alongScale, out double normalScale);
        // The declared widths include the horizontal scaling and the proportions of the text matrix.
        double width = font.Size * Math.Abs(span.HorizontalScale) * (normalScale > 0D ? alongScale / normalScale : 1D);
        if (!(width > 0D) || double.IsInfinity(width)) return null;
        double[] natural = new double[declared.Count];
        double declaredTotal = 0D, naturalTotal = 0D;
        for (int index = 0; index < natural.Length; index++) {
            if (!IsUnshapedSpacingCharacter(span.Text[index]) || !(declared[index] > 0D) && !(embedded && declared[index] == 0D)) return null;
            // The space of an installed font says nothing about the glyphs of an embedded font that has no space.
            natural[index] = embedded && span.Text[index] == ' ' && drawing.Fonts.ResolveForText(" ", font.FamilyName, font.Style, out _) == null ? declared[index]
                : pageContentBudget.GetSubstituteAdvance(drawing, font, span.Text[index]) * width;
            declaredTotal += declared[index];
            naturalTotal += natural[index];
        }
        if (!(naturalTotal > 0D)) return null;
        double scale = declaredTotal / naturalTotal, shift = 0D;
        // An installed font of similar proportions reads better evenly stretched than with gaps between its letters.
        // Text that the PDF sets in a fixed pitch keeps its columns.
        bool fixedPitch = (span.FontDescriptorFlags & 1) == 1 || span.BaseFont?.IndexOf("Courier", StringComparison.OrdinalIgnoreCase) >= 0;
        bool similar = !embedded && !fixedPitch && scale is >= 1D and <= 1.35D;
        bool fits = embedded || similar || scale < 1D;
        double tolerance = font.Size * (similar ? MaximumSimilarFontShift : MaximumSubstituteGlyphShift);
        for (int index = 0; index < natural.Length && fits; index++) {
            shift += natural[index] * scale - declared[index];
            fits = Math.Abs(shift) <= tolerance;
        }
        if (fits) return null;
        if (embedded) return natural.All(static advance => advance > 0D) ? natural : null;
        for (int index = 0; index < natural.Length; index++) natural[index] = natural[index] > 0D ? Math.Min(natural[index], declared[index]) : declared[index];
        return natural;
    }

    // The share of the font size that a glyph of a substitute font may stand beside its declared position.
    private const double MaximumSubstituteGlyphShift = 0.04D;
    private const double MaximumSimilarFontShift = 0.3D;

    // Character and word spacing move the next glyph without stretching the painted glyph.
    // Project these runs individually instead of fitting the whole run as a drawing label.
    private static bool TryAddSpacedText(OfficeDrawing drawing, double pageHeight, PdfTextSpan span, PageContentBudget pageContentBudget,
        double[]? substituteAdvances, System.Threading.CancellationToken cancellationToken) {
        // Nested forms, patterns and transparency groups share the render invocation token.
        cancellationToken = pageContentBudget.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        PdfPageClipPath? activeClip = span.ClipPath;
        OfficeClipPath? sharedClip = null;
        PdfPageClipPath sharedClipBounds = default;
        bool canCullClip = false;
        if (activeClip.HasValue) {
            PdfPageClipPath clip = activeClip.Value;
            if (clip.Width <= 0D || clip.Height <= 0D) return true;
            canCullClip = clip.IsRectangle || clip.ToOfficeClipPath(clip.X, clip.Y) != null;
            if (canCullClip && !HasVisibleOverlap(clip.X, clip.Y, clip.Width, clip.Height, drawing.Width, drawing.Height)) return true;
            if (canCullClip && !clip.IsRectangle && TryFitClipToDrawing(clip, drawing.Width, drawing.Height, out sharedClipBounds)) {
                if (sharedClipBounds.Width <= 0D || sharedClipBounds.Height <= 0D) return true;
                sharedClip = sharedClipBounds.ToOfficeClipPath(sharedClipBounds.X, sharedClipBounds.Y);
            }
        }
        if (!CanExpandSpacedText(span, substituteAdvances, pageContentBudget, cancellationToken, out double direction)) return false;
        IReadOnlyList<int> characterLengths = span.GlyphCharacterLengths!;
        IReadOnlyList<double> paintedAdvances = substituteAdvances ?? span.GlyphPaintedAdvances!;
        IReadOnlyList<double> characterAdvances = span.CharacterAdvances!;
        var measuredGlyphs = pageContentBudget.GetGlyphPaintBounds(drawing, span, out int run);
        var metrics = OfficeDrawingTextLayout.CreateMetrics(drawing, cancellationToken, shareFonts: true);
        // A path can contain thousands of commands. Retain it once for the run,
        // rather than cloning and rasterizing it separately for every glyph.
        OfficeDrawing? clippedGlyphDrawing = null;
        PdfPageClipPath? glyphClip = sharedClip == null ? span.ClipPath :
            PdfPageClipPath.Rectangle(sharedClipBounds.X, sharedClipBounds.Y, sharedClipBounds.Width, sharedClipBounds.Height);

        double radians = span.RotationDegrees * Math.PI / 180D;
        double alongX = Math.Cos(radians);
        double alongY = Math.Sin(radians);
        int characterOffset = 0;
        double offset = 0D;
        bool hasRoom = true;
        for (int index = 0; index < characterLengths.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = characterLengths[index];
            double x = span.X + alongX * offset;
            double y = span.Y + alongY * offset;
            var frame = GetTextFrame(pageHeight, x, y, span.FontSize, length, paintedAdvances[index]);
            // Repeated one-character glyphs use an allocation-free key. Multi-character
            // mappings must charge their materialization even when measurement is cached.
            if (length > 1) pageContentBudget.ChargePositionedTextWorkCharacters(length);
            char first = span.Text[characterOffset];
            string text = length == 1 && first >= ' ' && first <= '~' ? BasicLatinGlyphStrings[first - ' ']
                : span.Text.Substring(characterOffset, length);
            var key = (text, paintedAdvances[index]);
            bool measured = measuredGlyphs.TryGetValue(key, out var measurement);
            // Single-character keys are already shared strings. Charge their first
            // outline request of the run even when the resulting glyph is invisible.
            if (length == 1 && (!measured || measurement.Run != run)) pageContentBudget.ChargePositionedTextWorkCharacters(length);
            if (!measured) {
                var localFrame = GetTextFrame(span.FontSize, 0, 0, span.FontSize, length, paintedAdvances[index]);
                measurement = (run, MeasureTextPaintBounds(metrics, text, span, localFrame, span.FontSize, paintedAdvances[index], includeEmptyFrame: false));
                // Once this run alone fills the store, nothing in it can be dropped before the run ends.
                hasRoom = hasRoom && PageContentBudget.HasRoomForGlyphPaintBounds(measuredGlyphs, run);
                if (hasRoom) measuredGlyphs[key] = measurement;
            } else if (measurement.Run != run) {
                measurement.Run = run;
                measuredGlyphs[key] = measurement;
            }
            var localPaint = measurement.Paint;
            var paint = (Left: localPaint.Left + x, Top: localPaint.Top + frame.Y,
                Right: localPaint.Right + x, Bottom: localPaint.Bottom + frame.Y);
            if (HasPaintOverlap(drawing, paint, canCullClip ? activeClip : null)) {
                // Charge only visible scene expansion, before creating a drawing element.
                pageContentBudget.ChargePositionedTextCharacters(length);
                if (sharedClip != null && clippedGlyphDrawing == null) {
                    pageContentBudget.ChargeClippedTextFontCopyWork(drawing.Fonts.Faces.Count);
                    clippedGlyphDrawing = new OfficeDrawing(drawing.Width, drawing.Height) {
                        TextShapingProvider = drawing.TextShapingProvider,
                        TextShapingLanguage = drawing.TextShapingLanguage
                    };
                    clippedGlyphDrawing.Fonts.AddRange(drawing.Fonts);
                }
                PdfTextSpan glyph = span.WithPaintedGlyph(index, characterOffset, x, y, glyphClip, substituteAdvances?[index]);
                AddTextSpanCore(clippedGlyphDrawing ?? drawing, pageHeight, glyph, pageContentBudget, paint, cancellationToken);
            }
            // Stream origins instead of allocating an array for a potentially huge
            // off-page run. Nonpainting prefixes still move later glyphs correctly.
            int end = characterOffset + length;
            for (; characterOffset < end; characterOffset++) {
                cancellationToken.ThrowIfCancellationRequested();
                offset += characterAdvances[characterOffset] * direction;
            }
        }
        if (sharedClip != null && clippedGlyphDrawing != null && clippedGlyphDrawing.Elements.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            drawing.AddClippedDrawing(clippedGlyphDrawing, sharedClipBounds.X, sharedClipBounds.Y, sharedClip,
                -sharedClipBounds.X, -sharedClipBounds.Y);
        }
        return true;
    }

    // Characters drawn the same alone as inside a run: Latin letters and the general
    // punctuation, currency and letterlike symbols, excluding controls, format characters and marks.
    private static bool IsUnshapedSpacingCharacter(char character) {
        if (character >= ' ' && character <= '~') return true;
        // Ideographs, kana, their punctuation, full-width forms and composed Hangul syllables stand on their own.
        if (character is >= '\u3000' and <= '\u30FF' and not (>= '\u302A' and <= '\u302F' or '\u3099' or '\u309A') or
            >= '\u2E80' and <= '\u2FDF' or >= '\uF900' and <= '\uFAFF' or >= '\u3400' and <= '\u4DBF' or >= '\u4E00' and <= '\u9FFF' or >= '\uAC00' and <= '\uD7A3' or
            >= '\uFF01' and <= '\uFFEE' and not ('\uFF9E' or '\uFF9F')) return true;
        bool simpleBlock = character >= '\u00A0' && character <= '\u024F' ||
            character >= '\u2000' && character <= '\u205E' ||
            character >= '\u20A0' && character <= '\u20CF' ||
            character >= '\u2100' && character <= '\u214F';
        if (!simpleBlock) return false;
        System.Globalization.UnicodeCategory category = char.GetUnicodeCategory(character);
        return category is not (System.Globalization.UnicodeCategory.Control or System.Globalization.UnicodeCategory.Format or
            System.Globalization.UnicodeCategory.NonSpacingMark or System.Globalization.UnicodeCategory.SpacingCombiningMark or
            System.Globalization.UnicodeCategory.EnclosingMark or System.Globalization.UnicodeCategory.LineSeparator or
            System.Globalization.UnicodeCategory.ParagraphSeparator);
    }

    private static bool HasReflectedTextMatrix(PdfTextSpan span) =>
        span.TextToPageTransform is Matrix2D matrix && matrix.A * matrix.D - matrix.B * matrix.C < 0D;

    private static OfficeImageFrameTransform GetTextFrameTransform(PdfTextSpan span, double x, double baseline) =>
        // Baseline rotation alone loses the sign of the glyph's vertical axis.
        new(-span.RotationDegrees, x, baseline, flipVertical: HasReflectedTextMatrix(span));

    private static (double X, double Y, double Width, double Height) GetTextFrame(
        double pageHeight, double x, double y, double fontSize, int textLength, double advance) =>
        (x, pageHeight - y - fontSize, Math.Max(advance, textLength * fontSize * .55D), Math.Max(1D, fontSize * 1.25D));

    private static (double Left, double Top, double Right, double Bottom) GetTextPaintBounds(OfficeDrawing drawing, PdfTextSpan span,
        (double X, double Y, double Width, double Height) frame, double baseline, PageContentBudget pageContentBudget) {
        pageContentBudget.ChargePositionedTextWorkCharacters(span.Text.Length);
        return MeasureTextPaintBounds(OfficeDrawingTextLayout.CreateMetrics(drawing, pageContentBudget.CancellationToken, shareFonts: true),
            span.Text, span, frame, baseline, span.Advance);
    }

    // PDF glyph runs are already shaped and in painted order. Re-shaping or bidi reordering would
    // replace joining forms or reverse right-to-left runs. The projection marker
    // proves the code-to-glyph mapping for simple text too; SVG must not replace
    // those glyphs by asking a browser to load a PDF-only subset as a webfont.
    private static bool PreservesPaintedGlyphs(PdfTextSpan span) =>
        span.IsPaintedGlyphProjection;

    private static void MarkPaintedGlyphs(OfficeDrawing drawing, PdfTextSpan span) {
        if (span.OutlineStroke is { } stroke && span.TextRenderingMode is 1 or 2 or 5 or 6) {
            drawing.SetLastTextOutlineStroke(stroke.Color, stroke.Width, fillSuppressed: span.TextRenderingMode is 1 or 5, stroke.DashPattern, stroke.DashOffset, stroke.Cap, stroke.Join, stroke.MiterLimit);
        }
        if (span.OutlineStroke == null && span.TextRenderingMode is 1 or 5)
            drawing.SetLastTextOutlineStroke(OfficeColor.Transparent, 0D, fillSuppressed: true);
        if (span.LogicalDrawingText != null) drawing.SetLastTextPaintedProjection(span.LogicalDrawingText, span.Text);
        if (PreservesPaintedGlyphs(span)) drawing.MarkLastTextAsPaintedGlyphs();
    }

    private static (double Left, double Top, double Right, double Bottom) MeasureTextPaintBounds(OfficeRasterCanvas metrics, string text, PdfTextSpan span,
        (double X, double Y, double Width, double Height) frame, double baseline, double advance, bool includeEmptyFrame = true) {
        metrics.PreservePaintedGlyphOrder = PreservesPaintedGlyphs(span);
        var bounds = metrics.MeasurePositionedTextBounds(text, frame.X, frame.Y, frame.Width, frame.Height, Math.Max(1D, span.FontSize),
            ToOfficeFontInfo(span.BaseFont, span.FontSize, span.DrawingFontFamily, span.Bold, span.Italic),
            advance > 0D ? advance : frame.Width, OfficeAlignment.Left, OfficeTextFeatureSettings.Default, "", Math.Max(1D, span.FontSize),
            OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None);
        if (!bounds.HasInk && !includeEmptyFrame) return (0D, 0D, 0D, 0D);
        if (TryGetAffineTextLinearTransform(span, out OfficeTransform affineText)) {
            return OfficeTransform.Translate(-frame.X, -baseline).Then(affineText)
                .Then(OfficeTransform.Translate(frame.X, baseline))
                .TransformRectangleBounds(bounds.Left, bounds.Top, bounds.Right - bounds.Left, bounds.Bottom - bounds.Top);
        }
        return GetTextFrameTransform(span, frame.X, baseline).CreateDestinationTransform()
            .TransformRectangleBounds(bounds.Left, bounds.Top, bounds.Right - bounds.Left, bounds.Bottom - bounds.Top);
    }

    private static bool HasPaintOverlap(OfficeDrawing drawing,
        (double Left, double Top, double Right, double Bottom) paint, PdfPageClipPath? clip) =>
        HasVisibleOverlap(paint.Left, paint.Top, paint.Right - paint.Left, paint.Bottom - paint.Top, drawing.Width, drawing.Height) &&
        (!clip.HasValue || paint.Right > clip.Value.X && paint.Bottom > clip.Value.Y &&
            paint.Left < clip.Value.X + clip.Value.Width && paint.Top < clip.Value.Y + clip.Value.Height);

    private static bool CanExpandSpacedText(PdfTextSpan span, IReadOnlyList<double>? drawnAdvances, PageContentBudget pageContentBudget,
        System.Threading.CancellationToken cancellationToken,
        out double direction) {
        direction = 0D;
        cancellationToken.ThrowIfCancellationRequested();
        // PDF character codes are not shaping clusters. Expand only Latin, punctuation and
        // symbol characters that never join or combine; retain whole-run shaping for other
        // scripts, marks and emoji. Those need a shaped-glyph run contract at individual origins.
        if (span.HasActualText) return false;
        for (int index = 0; index < span.Text.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            pageContentBudget.ChargePositionedTextProjectionCharacters(1);
            if (!IsUnshapedSpacingCharacter(span.Text[index])) return false;
        }
        IReadOnlyList<int>? lengths = span.GlyphCharacterLengths;
        IReadOnlyList<double>? widths = drawnAdvances ?? span.GlyphPaintedAdvances;
        if (lengths == null || widths == null || lengths.Count == 0 || lengths.Count != widths.Count) return false;
        long count = 0;
        for (int index = 0; index < lengths.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (lengths[index] <= 0 || widths[index] <= 0D || double.IsNaN(widths[index]) || double.IsInfinity(widths[index])) return false;
            count += lengths[index];
        }
        if (count != span.Text.Length) return false;
        if (span.LogicalDrawingText is { } logical && logical.Length != span.Text.Length && lengths.Count > 1 &&
            span.LogicalGlyphTexts?.Count != lengths.Count)
            return false;
        return PdfTextAdvanceProjection.TryGetResolvedDirection(span, cancellationToken, out direction);
    }

    internal sealed partial class PageContentBudget {
        private Dictionary<(string Family, OfficeFontStyle Style, char Character), double>? _substituteAdvances;

        /// <summary>Returns the advance of a character in the font drawn for one that is not in the file, as a share of the font size.</summary>
        internal double GetSubstituteAdvance(OfficeDrawing drawing, OfficeFontInfo font, char character) {
            var key = (font.FamilyName, font.Style, character);
            if (_substituteAdvances != null && _substituteAdvances.TryGetValue(key, out double advance)) return advance;
            const double Size = 100D;
            // One character needs no shaping, which the page's limits count when the text is drawn.
            advance = OfficeDrawingTextLayout.CreateUnshapedMetrics(drawing)
                .MeasureText(character.ToString(), Size, font.FamilyName, font.Style) / Size;
            (_substituteAdvances ??= new())[key] = advance;
            return advance;
        }

        private const int MaximumGlyphPaintBounds = 256;
        private const int MaximumGlyphPaintBoundStyles = 64;
        private Dictionary<GlyphPaintStyle, Dictionary<(string Text, double Advance), (int Run, (double Left, double Top, double Right, double Bottom) Paint)>>? _glyphPaintBounds;
        private int _glyphPaintRuns;

        /// <summary>
        /// Returns the paint bounds measured so far, relative to the glyph origin, for glyphs painted like those of
        /// <paramref name="span"/>. Pages repeat the same letters in many runs, so later runs reuse them.
        /// </summary>
        internal Dictionary<(string Text, double Advance), (int Run, (double Left, double Top, double Right, double Bottom) Paint)>
            GetGlyphPaintBounds(OfficeDrawing drawing, PdfTextSpan span, out int run) {
            run = ++_glyphPaintRuns;
            _glyphPaintBounds ??= new();
            // Only the axes shape a glyph's bounds; the translation differs for every run.
            Matrix2D? axes = span.TextToPageTransform is Matrix2D matrix ? new Matrix2D(matrix.A, matrix.B, matrix.C, matrix.D, 0D, 0D) : null;
            var style = new GlyphPaintStyle(drawing, drawing.Fonts.SelectionGeneration, span.BaseFont, span.DrawingFontFamily, span.FontSize, span.Bold, span.Italic,
                PreservesPaintedGlyphs(span), axes, span.RotationDegrees, span.CharacterAdvanceDirection);
            if (!_glyphPaintBounds.TryGetValue(style, out var bounds)) {
                if (_glyphPaintBounds.Count >= MaximumGlyphPaintBoundStyles) _glyphPaintBounds.Clear();
                _glyphPaintBounds.Add(style, bounds = new());
            }
            return bounds;
        }

        /// <summary>
        /// Makes room by dropping what only earlier runs used. Entries of the current <paramref name="run"/> stay, so
        /// the work a run is charged for never depends on the runs before it.
        /// </summary>
        internal static bool HasRoomForGlyphPaintBounds(
            Dictionary<(string Text, double Advance), (int Run, (double Left, double Top, double Right, double Bottom) Paint)> bounds, int run) {
            if (bounds.Count < MaximumGlyphPaintBounds) return true;
            foreach (var key in bounds.Where(entry => entry.Value.Run != run).Select(static entry => entry.Key).ToList()) bounds.Remove(key);
            return bounds.Count < MaximumGlyphPaintBounds;
        }

        // Everything besides text and advance that MeasureTextPaintBounds reads. Annotations can add fonts to a
        // drawing after its page content was measured.
        private readonly record struct GlyphPaintStyle(OfficeDrawing Drawing, object FontGeneration, string? BaseFont, string? DrawingFontFamily, double FontSize,
            bool Bold, bool Italic, bool PreservesGlyphs, Matrix2D? Axes, double RotationDegrees, double AdvanceDirection);
    }
}
