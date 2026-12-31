namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>Adds an unwrapped line that stays whole when it is wider than its rectangle.</summary>
    internal OfficeDrawing AddWholeText(string text, double x, double y, double width, double height, OfficeFontInfo font, OfficeColor color,
        OfficeAlignment alignment, double lineHeight, double rotationDegrees = 0D, double? rotationCenterX = null, double? rotationCenterY = null) =>
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, OfficeTextVerticalAlignment.Top, rotationDegrees,
            rotationCenterX, rotationCenterY, wrapText: false, shrinkToFit: false, stackedText: false, flipHorizontal: false, flipVertical: false,
            padding: null, paragraphIndent: null, OfficeTextOverflowBehavior.Clip, textAdvanceWidth: null, OfficeTextDecorationStyle.None,
            OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal, allowOverflow: false);

    internal OfficeDrawing AddPositionedTextWithNaturalAdvance(
        string text, double x, double y, double width, double height,
        OfficeFontInfo? font, OfficeColor? color, double? lineHeight,
        OfficeTextDirection textDirection = OfficeTextDirection.Auto) =>
        AddPositionedTextWithResolvedDirection(text, x, y, width, height, font, color, lineHeight,
            textAdvanceWidth: null, textDirection: textDirection);

    internal OfficeDrawing AddPositionedTextWithResolvedDirection(
        string text, double x, double y, double width, double height,
        OfficeFontInfo? font, OfficeColor? color, double? lineHeight,
        double? textAdvanceWidth, OfficeTextDirection textDirection) =>
        AddTextCore(text, x, y, width, height, font, color, OfficeAlignment.Left, lineHeight,
            OfficeTextVerticalAlignment.Top, 0D, null, null, false, false, false, false, false, null, null,
            OfficeTextOverflowBehavior.Clip, textAdvanceWidth,
            OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal,
            baselineLevel: 0, baselineScale: 1D, baselineOffset: 0D, decorationColor: null,
            featureSettings: null, fontPalette: null, allowOverflow: true, textDirection: textDirection,
            clipToFrame: false);

    internal OfficeDrawing AddClippedPositionedTextWithNaturalAdvance(
        string text, double x, double y, double width, double height,
        double clipX, double clipY, OfficeClipPath clipPath,
        OfficeFontInfo? font, OfficeColor? color, double? lineHeight,
        OfficeTextDirection textDirection = OfficeTextDirection.Auto) =>
        AddClippedPositionedTextWithResolvedDirection(text, x, y, width, height,
            clipX, clipY, clipPath, font, color, lineHeight,
            textAdvanceWidth: null, textDirection: textDirection);

    internal OfficeDrawing AddClippedPositionedTextWithResolvedDirection(
        string text, double x, double y, double width, double height,
        double clipX, double clipY, OfficeClipPath clipPath,
        OfficeFontInfo? font, OfficeColor? color, double? lineHeight,
        double? textAdvanceWidth, OfficeTextDirection textDirection) {
        ArgumentNullException.ThrowIfNull(clipPath);
        ValidateFiniteNonNegative(clipX, nameof(clipX));
        ValidateFiniteNonNegative(clipY, nameof(clipY));
        if (EndsBeyond(clipX, clipPath.Width, Width) || EndsBeyond(clipY, clipPath.Height, Height))
            throw new ArgumentOutOfRangeException(nameof(clipPath), "Text clip must fit inside the drawing bounds.");
        var clipped = new OfficeDrawing(Math.Max(0.01D, clipPath.Width), Math.Max(0.01D, clipPath.Height));
        clipped.AddTextCore(text, x - clipX, y - clipY, width, height, font, color, OfficeAlignment.Left, lineHeight,
            OfficeTextVerticalAlignment.Top, 0D, null, null, false, false, false, false, false, null, null,
            OfficeTextOverflowBehavior.Clip, textAdvanceWidth,
            OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal,
            baselineLevel: 0, baselineScale: 1D, baselineOffset: 0D, decorationColor: null,
            featureSettings: null, fontPalette: null, allowOverflow: true, textDirection: textDirection,
            clipToFrame: false);
        return AddClippedDrawing(clipped, clipX, clipY, clipPath);
    }

    /// <summary>Marks the text run added last, directly or inside its clip group, as painted glyphs.</summary>
    internal void MarkLastTextAsPaintedGlyphs() {
        if (Elements.Count == 0) return;
        OfficeDrawingElement last = Elements[Elements.Count - 1];
        // Group.Drawing returns a copy; mark the retained inner drawing that renderers read.
        if (last is OfficeDrawingGroup group && group.InnerDrawing.Elements.Count > 0) {
            last = group.InnerDrawing.Elements[group.InnerDrawing.Elements.Count - 1];
        }
        if (last is OfficeDrawingText text) text.PreservesPaintedGlyphs = true;
    }

    /// <summary>Forbids to imitate bold or italic in all text of the drawing, including nested groups.</summary>
    internal void SetUnsynthesizedStyles(OfficeFontStyle styles) {
        foreach (OfficeDrawingElement element in Elements) SetUnsynthesizedStyles(element, styles);
    }

    /// <summary>Forbids to imitate bold or italic in the last text element.</summary>
    internal void SetLastTextUnsynthesizedStyles(OfficeFontStyle styles) {
        if (Elements.Count > 0) SetUnsynthesizedStyles(Elements[Elements.Count - 1], styles);
    }

    private static void SetUnsynthesizedStyles(OfficeDrawingElement element, OfficeFontStyle styles) {
        if (element is OfficeDrawingText text) text.UnsynthesizedStyles = styles;
        else if (element is OfficeDrawingGroup group) group.InnerDrawing.SetUnsynthesizedStyles(styles);
    }

    /// <summary>Attaches retained glyphs to the last ordinary positioned text element.</summary>
    internal void MarkLastTextWithPreparedShaping(OfficePreparedTextShaping prepared) {
        ArgumentNullException.ThrowIfNull(prepared);
        if (Elements.Count == 0) throw new InvalidOperationException("No text element is available for prepared shaping.");
        OfficeDrawingElement last = Elements[Elements.Count - 1];
        if (last is OfficeDrawingGroup group && group.InnerDrawing.Elements.Count > 0)
            last = group.InnerDrawing.Elements[group.InnerDrawing.Elements.Count - 1];
        if (last is not OfficeDrawingText text || text.WrapText || text.ShrinkToFit || text.StackedText ||
            text.TextDirection == OfficeTextDirection.TopToBottom || text.RasterText.IndexOfAny(new[] { '\r', '\n' }) >= 0)
            throw new InvalidOperationException("Prepared shaping requires one already-positioned horizontal text slice.");
        if (!string.Equals(OfficeArabicTextShaper.ToLogicalText(text.Text), prepared.Text, StringComparison.Ordinal))
            throw new ArgumentException("Prepared shaping must describe the complete text element.", nameof(prepared));
        text.SetPaintedText(prepared.Text, prepared.Text);
        text.PreparedShaping = prepared;
    }

    internal void SetLastTextOutlineStroke(OfficeColor color, double width, bool fillSuppressed, IReadOnlyList<double>? dashPattern = null, double dashOffset = 0D,
        OfficeStrokeLineCap cap = OfficeStrokeLineCap.Butt, OfficeStrokeLineJoin join = OfficeStrokeLineJoin.Miter, double miterLimit = 10D) {
        if (Elements.Count == 0) return;
        OfficeDrawingElement last = Elements[Elements.Count - 1];
        if (last is OfficeDrawingGroup group && group.InnerDrawing.Elements.Count > 0)
            last = group.InnerDrawing.Elements[group.InnerDrawing.Elements.Count - 1];
        if (last is not OfficeDrawingText text) return;
        text.OutlineStrokeColor = color;
        text.OutlineStrokeWidth = width;
        text.FillSuppressed = fillSuppressed;
        text.OutlineStrokeDashPattern = dashPattern == null ? null : new List<double>(dashPattern).AsReadOnly();
        text.OutlineStrokeDashOffset = dashOffset;
        text.OutlineStrokeLineCap = cap;
        text.OutlineStrokeLineJoin = join;
        text.OutlineStrokeMiterLimit = miterLimit;
    }

    internal void SetLastTextPaintedProjection(string logicalText, string paintedText) {
        if (Elements.Count == 0) return;
        OfficeDrawingElement last = Elements[Elements.Count - 1];
        if (last is OfficeDrawingGroup group && group.InnerDrawing.Elements.Count > 0)
            last = group.InnerDrawing.Elements[group.InnerDrawing.Elements.Count - 1];
        if (last is OfficeDrawingText text) text.SetPaintedText(logicalText, paintedText);
    }

    /// <summary>Places every character of the last text on its own while the run stays one element.</summary>
    internal void SetLastTextCharacterPlacements(IReadOnlyList<(double Offset, double Width)> placements) {
        if (Elements.Count == 0) return;
        OfficeDrawingElement last = Elements[Elements.Count - 1];
        if (last is OfficeDrawingGroup group && group.InnerDrawing.Elements.Count > 0)
            last = group.InnerDrawing.Elements[group.InnerDrawing.Elements.Count - 1];
        if (last is OfficeDrawingText text && text.RasterText.Length == placements.Count) text.CharacterPlacements = placements;
    }

    /// <summary>Retains an affine glyph placement without transforming its outline pen.</summary>
    internal void SetLastTextGlyphTransform(OfficeTransform transform) {
        if (Elements.Count == 0) return;
        OfficeDrawingElement last = Elements[Elements.Count - 1];
        if (last is OfficeDrawingGroup group && group.InnerDrawing.Elements.Count > 0)
            last = group.InnerDrawing.Elements[group.InnerDrawing.Elements.Count - 1];
        if (last is OfficeDrawingText text) text.GlyphTransform = transform;
    }

    /// <summary>Adds a resolved source text run with its glyph advance and a destination-space rotation or mirror transform. Source text is clipped, never shortened with an ellipsis.</summary>
#pragma warning disable RS0027 // Overloads differ by required parameters; optional ones stay last.
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public OfficeDrawing AddPositionedText(
#pragma warning restore RS0026
#pragma warning restore RS0027
        string text, double x, double y, double width, double height,
        OfficeImageFrameTransform frameTransform,
        OfficeFontInfo? font = null, OfficeColor? color = null,
        OfficeAlignment alignment = OfficeAlignment.Left,
        double? lineHeight = null, double? textAdvanceWidth = null) =>
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight,
            OfficeTextVerticalAlignment.Top, frameTransform.RotationDegrees, frameTransform.CenterX, frameTransform.CenterY,
            false, false, false, frameTransform.FlipHorizontal, frameTransform.FlipVertical, null, null,
            OfficeTextOverflowBehavior.Clip, textAdvanceWidth ?? width,
            OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal, allowOverflow: false);

    /// <summary>Adds a transformed source text run inside a drawing-local clip path, retaining the resolved glyph advance and complete source text.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public OfficeDrawing AddClippedPositionedText(
#pragma warning restore RS0026
        string text, double x, double y, double width, double height,
        double clipX, double clipY, OfficeClipPath clipPath,
        OfficeImageFrameTransform frameTransform,
        OfficeFontInfo? font = null, OfficeColor? color = null,
        OfficeAlignment alignment = OfficeAlignment.Left,
        double? lineHeight = null, double? textAdvanceWidth = null) {
        ArgumentNullException.ThrowIfNull(clipPath);
        ValidateFiniteNonNegative(clipX, nameof(clipX));
        ValidateFiniteNonNegative(clipY, nameof(clipY));
        if (EndsBeyond(clipX, clipPath.Width, Width) || EndsBeyond(clipY, clipPath.Height, Height))
            throw new ArgumentOutOfRangeException(nameof(clipPath), "Text clip must fit inside the drawing bounds.");
        var clipped = new OfficeDrawing(Math.Max(0.01D, clipPath.Width), Math.Max(0.01D, clipPath.Height));
        clipped.AddTextCore(text, x - clipX, y - clipY, width, height, font, color, alignment, lineHeight,
            OfficeTextVerticalAlignment.Top, frameTransform.RotationDegrees, frameTransform.CenterX - clipX, frameTransform.CenterY - clipY,
            false, false, false, frameTransform.FlipHorizontal, frameTransform.FlipVertical, null, null,
            OfficeTextOverflowBehavior.Clip, textAdvanceWidth ?? width,
            OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal, allowOverflow: true);
        return AddClippedDrawing(clipped, clipX, clipY, clipPath);
    }
}
