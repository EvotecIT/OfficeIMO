namespace OfficeIMO.Drawing;

/// <summary>
/// Positioned text box inside an <see cref="OfficeDrawing"/> canvas.
/// Coordinates use the drawing's local top-left coordinate space.
/// </summary>
public sealed class OfficeDrawingText : OfficeDrawingElement {
    /// <summary>Creates a positioned drawing text box with typed decoration and baseline styling.</summary>
    public OfficeDrawingText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeFontInfo? font = null,
        OfficeColor? color = null,
        OfficeAlignment alignment = OfficeAlignment.Left,
        double? lineHeight = null,
        OfficeTextVerticalAlignment verticalAlignment = OfficeTextVerticalAlignment.Top,
        double rotationDegrees = 0D,
        double? rotationCenterX = null,
        double? rotationCenterY = null,
        bool wrapText = false,
        bool shrinkToFit = false,
        bool stackedText = false,
        bool flipHorizontal = false,
        bool flipVertical = false,
        OfficeTextPadding? padding = null,
        OfficeTextParagraphIndent? paragraphIndent = null,
        OfficeTextDecorationStyle underlineStyle = OfficeTextDecorationStyle.None,
        OfficeTextDecorationStyle strikethroughStyle = OfficeTextDecorationStyle.None,
        OfficeTextBaseline baseline = OfficeTextBaseline.Normal)
        : this(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent, OfficeTextOverflowBehavior.Ellipsis, null, underlineStyle, strikethroughStyle, baseline) {
    }

    internal OfficeDrawingText(string text, double x, double y, double width, double height, OfficeFontInfo? font, OfficeColor? color, OfficeAlignment alignment, double? lineHeight, OfficeTextVerticalAlignment verticalAlignment, double rotationDegrees, double? rotationCenterX, double? rotationCenterY, bool wrapText, bool shrinkToFit, bool stackedText, bool flipHorizontal, bool flipVertical, OfficeTextPadding? padding, OfficeTextParagraphIndent? paragraphIndent, OfficeTextOverflowBehavior overflowBehavior, double? textAdvanceWidth, OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle, OfficeTextBaseline baseline)
        : this(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent, overflowBehavior, textAdvanceWidth, underlineStyle, strikethroughStyle, baseline, DefaultBaselineLevel(baseline)) {
    }

    internal OfficeDrawingText(string text, double x, double y, double width, double height, OfficeFontInfo? font, OfficeColor? color, OfficeAlignment alignment, double? lineHeight, OfficeTextVerticalAlignment verticalAlignment, double rotationDegrees, double? rotationCenterX, double? rotationCenterY, bool wrapText, bool shrinkToFit, bool stackedText, bool flipHorizontal, bool flipVertical, OfficeTextPadding? padding, OfficeTextParagraphIndent? paragraphIndent, OfficeTextOverflowBehavior overflowBehavior, double? textAdvanceWidth, OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle, OfficeTextBaseline baseline, int baselineLevel)
        : this(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent, overflowBehavior, textAdvanceWidth, underlineStyle, strikethroughStyle, baseline, baselineLevel,
            OfficeTextScriptGeometry.Resolve((font ?? OfficeFontInfo.Default).Size, baselineLevel).RenderedFontSize / (font ?? OfficeFontInfo.Default).Size,
            OfficeTextScriptGeometry.Resolve((font ?? OfficeFontInfo.Default).Size, baselineLevel).BaselineOffset) {
    }

    internal OfficeDrawingText(string text, double x, double y, double width, double height, OfficeFontInfo? font, OfficeColor? color, OfficeAlignment alignment, double? lineHeight, OfficeTextVerticalAlignment verticalAlignment, double rotationDegrees, double? rotationCenterX, double? rotationCenterY, bool wrapText, bool shrinkToFit, bool stackedText, bool flipHorizontal, bool flipVertical, OfficeTextPadding? padding, OfficeTextParagraphIndent? paragraphIndent, OfficeTextOverflowBehavior overflowBehavior, double? textAdvanceWidth, OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle, OfficeTextBaseline baseline, int baselineLevel, double baselineScale, double baselineOffset, OfficeColor? decorationColor = null, OfficeTextFeatureSettings? featureSettings = null, string? fontPalette = null, OfficeTextDirection textDirection = OfficeTextDirection.Auto) {
        ArgumentNullException.ThrowIfNull(text);

        ValidateFinite(x, nameof(x));
        ValidateFinite(y, nameof(y));
        ValidatePositiveFinite(width, nameof(width));
        ValidatePositiveFinite(height, nameof(height));
        ValidateFinite(rotationDegrees, nameof(rotationDegrees));
        if (lineHeight.HasValue) {
            ValidatePositiveFinite(lineHeight.Value, nameof(lineHeight));
        }
        if (!Enum.IsDefined(typeof(OfficeTextOverflowBehavior), overflowBehavior)) {
            throw new ArgumentOutOfRangeException(nameof(overflowBehavior));
        }
        if (textAdvanceWidth.HasValue) {
            ValidatePositiveFinite(textAdvanceWidth.Value, nameof(textAdvanceWidth));
        }
        if (!Enum.IsDefined(typeof(OfficeTextDecorationStyle), underlineStyle)) {
            throw new ArgumentOutOfRangeException(nameof(underlineStyle));
        }
        if (!Enum.IsDefined(typeof(OfficeTextDecorationStyle), strikethroughStyle)) {
            throw new ArgumentOutOfRangeException(nameof(strikethroughStyle));
        }
        if (!Enum.IsDefined(typeof(OfficeTextBaseline), baseline)) {
            throw new ArgumentOutOfRangeException(nameof(baseline));
        }
        if (!Enum.IsDefined(typeof(OfficeTextDirection), textDirection)) {
            throw new ArgumentOutOfRangeException(nameof(textDirection));
        }
        if (baselineLevel < -32 || baselineLevel > 32
            || baseline == OfficeTextBaseline.Normal && baselineLevel != 0
            || baseline == OfficeTextBaseline.Superscript && baselineLevel <= 0
            || baseline == OfficeTextBaseline.Subscript && baselineLevel >= 0) {
            throw new ArgumentOutOfRangeException(nameof(baselineLevel), "The cumulative baseline level must agree with the baseline direction and be between -32 and 32.");
        }
        if (double.IsNaN(baselineScale) || double.IsInfinity(baselineScale) || baselineScale <= 0D) throw new ArgumentOutOfRangeException(nameof(baselineScale));
        ValidateFinite(baselineOffset, nameof(baselineOffset));

        Text = text;
        RasterText = text;
        X = x;
        Y = y;
        Width = width;
        Height = height;
        Font = font ?? OfficeFontInfo.Default;
        Color = color;
        Alignment = alignment;
        LineHeight = lineHeight;
        VerticalAlignment = verticalAlignment;
        RotationDegrees = rotationDegrees;
        RotationCenterX = rotationCenterX ?? x + width / 2D;
        RotationCenterY = rotationCenterY ?? y + height / 2D;
        WrapText = wrapText;
        ShrinkToFit = shrinkToFit;
        StackedText = stackedText;
        FlipHorizontal = flipHorizontal;
        FlipVertical = flipVertical;
        Padding = padding ?? OfficeTextPadding.Empty;
        ParagraphIndent = paragraphIndent ?? OfficeTextParagraphIndent.Empty;
        OverflowBehavior = overflowBehavior;
        TextAdvanceWidth = textAdvanceWidth;
        UnderlineStyle = underlineStyle != OfficeTextDecorationStyle.None
            ? underlineStyle
            : Font.IsUnderline ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
        StrikethroughStyle = strikethroughStyle != OfficeTextDecorationStyle.None
            ? strikethroughStyle
            : Font.IsStrikethrough ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
        DecorationColor = decorationColor ?? color;
        FeatureSettings = featureSettings ?? OfficeTextFeatureSettings.Default;
        FontPalette = string.IsNullOrWhiteSpace(fontPalette) ? "normal" : fontPalette!.Trim();
        TextDirection = textDirection;
        Baseline = baseline;
        BaselineLevel = baselineLevel;
        BaselineScale = baselineScale;
        BaselineOffset = baselineOffset;
        ValidateFinite(RotationCenterX, nameof(rotationCenterX));
        ValidateFinite(RotationCenterY, nameof(rotationCenterY));
        if (Padding.Horizontal >= Width || Padding.Vertical >= Height) {
            throw new ArgumentOutOfRangeException(nameof(padding), "Text padding must leave a positive content rectangle.");
        }
    }

    /// <summary>Editable logical text content. PDF glyph aliases used for rendering stay internal.</summary>
    public string Text { get; private set; }
    /// <summary>Exact painted glyph names used by the raster renderer when a PDF scene preserves editable source text.</summary>
    internal string RasterText { get; private set; } = string.Empty;
    internal OfficePreparedTextShaping? PreparedShaping { get; set; }
    /// <summary>The bold and italic styles that must not be imitated for characters whose face lacks them.</summary>
    internal OfficeFontStyle UnsynthesizedStyles { get; set; }
    // Math density scales drawing geometry without changing the authored font size.
    internal double FontMetricScale { get; set; } = 1D;
    internal void SetPaintedText(string logicalText, string paintedText) {
        Text = logicalText;
        RasterText = paintedText;
        PreparedShaping = null;
    }

    /// <summary>Text box horizontal position inside the drawing.</summary>
    public double X { get; }

    /// <summary>Text box vertical position inside the drawing.</summary>
    public double Y { get; }

    /// <summary>Text box width.</summary>
    public double Width { get; }

    /// <summary>Text box height.</summary>
    public double Height { get; }

    /// <summary>Font descriptor for the text.</summary>
    public OfficeFontInfo Font { get; }

    /// <summary>Optional text color. Null lets renderers choose their default text color.</summary>
    public OfficeColor? Color { get; }

    /// <summary>Horizontal text alignment inside the text box.</summary>
    public OfficeAlignment Alignment { get; }

    /// <summary>Optional line height in drawing units. Null lets renderers use their default line height.</summary>
    public double? LineHeight { get; }

    /// <summary>Vertical placement of text inside the drawing text box.</summary>
    public OfficeTextVerticalAlignment VerticalAlignment { get; }

    /// <summary>Clockwise text rotation in degrees.</summary>
    public double RotationDegrees { get; }

    /// <summary>X coordinate of the text rotation center in the drawing's local coordinate space.</summary>
    public double RotationCenterX { get; }

    /// <summary>Y coordinate of the text rotation center in the drawing's local coordinate space.</summary>
    public double RotationCenterY { get; }

    /// <summary>Whether renderers should wrap text to the text box width.</summary>
    public bool WrapText { get; }

    /// <summary>Whether renderers should reduce font size when text overflows the text box.</summary>
    public bool ShrinkToFit { get; }

    /// <summary>Whether renderers should lay text out as upright stacked characters.</summary>
    public bool StackedText { get; }

    /// <summary>Explicit text-flow direction, including top-to-bottom shaped text.</summary>
    public OfficeTextDirection TextDirection { get; }

    /// <summary>
    /// The alignment with <see cref="OfficeAlignment.Start"/> and <see cref="OfficeAlignment.End"/> resolved to the edge the
    /// text's base direction puts them on; other values are unchanged.
    /// </summary>
    internal OfficeAlignment DirectionalAlignment {
        get {
            if (Alignment is not (OfficeAlignment.Start or OfficeAlignment.End)) return Alignment;
            OfficeTextDirection direction = PreservesPaintedGlyphs ? OfficeTextDirection.LeftToRight : TextDirection;
            if (direction == OfficeTextDirection.Auto) direction = OfficeTextElements.ResolveBaseDirection(RasterText);
            return OfficeAlignmentResolver.ToPhysical(Alignment, direction == OfficeTextDirection.RightToLeft);
        }
    }

    /// <summary>Whether renderers should mirror the text frame horizontally around the rotation center.</summary>
    public bool FlipHorizontal { get; }

    /// <summary>Whether renderers should mirror the text frame vertically around the rotation center.</summary>
    public bool FlipVertical { get; }

    /// <summary>Insets applied inside the text frame before text layout.</summary>
    public OfficeTextPadding Padding { get; }

    /// <summary>First-line and continuation-line offsets applied inside the text frame.</summary>
    public OfficeTextParagraphIndent ParagraphIndent { get; }

    /// <summary>Controls whether overflowing text is shortened or retained for caller-owned clipping.</summary>
    public OfficeTextOverflowBehavior OverflowBehavior { get; }

    /// <summary>
    /// Optional resolved horizontal text advance retained by layout-aware producers.
    /// SVG and raster exporters use it to keep adjacent positioned runs aligned across font engines.
    /// </summary>
    public double? TextAdvanceWidth { get; }

    /// <summary>Resolved underline pattern.</summary>
    public OfficeTextDecorationStyle UnderlineStyle { get; }

    /// <summary>Resolved strikethrough pattern.</summary>
    public OfficeTextDecorationStyle StrikethroughStyle { get; }

    /// <summary>Optional underline and strikethrough color. Null uses the text color.</summary>
    public OfficeColor? DecorationColor { get; }

    /// <summary>Resolved text baseline placement.</summary>
    public OfficeTextBaseline Baseline { get; }

    /// <summary>OpenType feature selections used by text shaping.</summary>
    public OfficeTextFeatureSettings FeatureSettings { get; }

    /// <summary>Resolved color-font palette selection.</summary>
    public string FontPalette { get; }

    /// <summary>Resolved cumulative superscript or subscript nesting level.</summary>
    public int BaselineLevel { get; }

    /// <summary>Resolved cumulative script font-size scale.</summary>
    public double BaselineScale { get; private set; }

    /// <summary>Resolved cumulative top-down baseline displacement; negative values raise text.</summary>
    public double BaselineOffset { get; private set; }

    /// <summary>Whether the text frame has non-zero padding.</summary>
    public bool HasPadding => !Padding.IsEmpty;

    /// <summary>Whether the text frame has non-zero paragraph indentation.</summary>
    public bool HasParagraphIndent => !ParagraphIndent.IsEmpty;

    /// <summary>Whether the text frame applies rotation or mirroring.</summary>
    public bool HasFrameTransform => Math.Abs(RotationDegrees) > 0.000001D || FlipHorizontal || FlipVertical;

    /// <summary>Creates the reusable destination-space frame transform for this text box.</summary>
    public OfficeImageFrameTransform CreateFrameTransform() => new OfficeImageFrameTransform(RotationDegrees, RotationCenterX, RotationCenterY, FlipHorizontal, FlipVertical);

    /// <summary>Creates a detached copy of this positioned text box.</summary>
    public OfficeDrawingText Clone() => CloneWithFont(Font);

    internal OfficeDrawingText CloneWithFont(OfficeFontInfo font) {
        var clone = new OfficeDrawingText(Text, X, Y, Width, Height, font, Color, Alignment, LineHeight, VerticalAlignment, RotationDegrees, RotationCenterX, RotationCenterY, WrapText, ShrinkToFit, StackedText, FlipHorizontal, FlipVertical, Padding, ParagraphIndent, OverflowBehavior, TextAdvanceWidth, UnderlineStyle, StrikethroughStyle, Baseline, BaselineLevel, BaselineScale, BaselineOffset, DecorationColor, FeatureSettings, FontPalette, TextDirection);
        CopyPaintTo(clone);
        return clone;
    }

    // Nested placement, recoloring and font clones must retain the same painted
    // glyphs and pen state; reconstructing the public text box alone loses them.
    internal void CopyPaintTo(OfficeDrawingText target) {
        target.PreservesPaintedGlyphs = PreservesPaintedGlyphs;
        target.CharacterPlacements = CharacterPlacements;
        target.RasterText = RasterText;
        target.PreparedShaping = string.Equals(target.Font.FamilyName, Font.FamilyName, StringComparison.OrdinalIgnoreCase)
            && target.Font.Face.Equals(Font.Face) ? PreparedShaping : null;
        target.FontMetricScale = FontMetricScale;
        target.UnsynthesizedStyles = UnsynthesizedStyles;
        target.ClipToFrame = ClipToFrame;
        target.GlyphTransform = GlyphTransform;
        target.OutlineStrokeColor = OutlineStrokeColor;
        target.OutlineStrokeWidth = OutlineStrokeWidth;
        target.OutlineStrokeDashPattern = OutlineStrokeDashPattern == null
            ? null : new List<double>(OutlineStrokeDashPattern).AsReadOnly();
        target.OutlineStrokeDashOffset = OutlineStrokeDashOffset;
        target.OutlineStrokeLineCap = OutlineStrokeLineCap;
        target.OutlineStrokeLineJoin = OutlineStrokeLineJoin;
        target.OutlineStrokeMiterLimit = OutlineStrokeMiterLimit;
        target.FillSuppressed = FillSuppressed;
    }

    /// <summary>
    /// Transforms positioned glyph contours before filling or stroking them.
    /// The pen width and dash pattern remain in destination drawing units.
    /// </summary>
    internal OfficeTransform? GlyphTransform { get; set; }

    /// <summary>
    /// Optional glyph-outline stroke paint (PDF text rendering modes 1, 2, 5 and 6). Raster renderers stroke the
    /// same contours they fill; consumers without outline stroking keep the fill colour.
    /// </summary>
    internal OfficeColor? OutlineStrokeColor { get; set; }

    /// <summary>Glyph-outline stroke width in drawing units; zero paints the thinnest device line.</summary>
    internal double OutlineStrokeWidth { get; set; }
    internal IReadOnlyList<double>? OutlineStrokeDashPattern { get; set; }
    internal double OutlineStrokeDashOffset { get; set; }
    internal OfficeStrokeLineCap OutlineStrokeLineCap { get; set; } = OfficeStrokeLineCap.Butt;
    internal OfficeStrokeLineJoin OutlineStrokeLineJoin { get; set; } = OfficeStrokeLineJoin.Miter;
    internal double OutlineStrokeMiterLimit { get; set; } = 10D;

    /// <summary>True when only the outline stroke paints (PDF modes 1 and 5); <see cref="Color"/> then names the stroke.</summary>
    internal bool FillSuppressed { get; set; }

    /// <summary>Whether a positioned run's layout frame is also an authored paint clip.</summary>
    internal bool ClipToFrame { get; set; } = true;

    /// <summary>
    /// Marks a run whose characters already name shaped glyphs in painted left-to-right order, such
    /// as a positioned glyph run imported from PDF. Renderers draw it without contextual shaping or
    /// bidirectional reordering, which would otherwise replace or reverse the painted glyphs.
    /// </summary>
    internal bool PreservesPaintedGlyphs { get; set; }

    /// <summary>
    /// Where each character of a single-line run starts, measured from <see cref="X"/>, and how wide it is drawn. Set when the
    /// source declares positions that the drawn font does not reproduce; the run stays one element with its complete text.
    /// </summary>
    internal IReadOnlyList<(double Offset, double Width)>? CharacterPlacements { get; set; }

    /// <summary>Returns the painted characters of a run with <see cref="CharacterPlacements"/> as separate positioned texts.</summary>
    internal IEnumerable<OfficeDrawingText> EnumeratePlacedCharacters() {
        IReadOnlyList<(double Offset, double Width)> placements = CharacterPlacements!;
        for (int index = 0; index < placements.Count && index < RasterText.Length; index++) {
            if (char.IsWhiteSpace(RasterText[index])) continue;
            (double offset, double width) = placements[index];
            string character = RasterText[index].ToString();
            var placed = new OfficeDrawingText(Text.Length == RasterText.Length ? Text[index].ToString() : character, X + offset, Y, Math.Max(width, Font.Size * .55D), Height, Font, Color,
                OfficeAlignment.Left, LineHeight, VerticalAlignment, RotationDegrees, RotationCenterX, RotationCenterY,
                false, false, false, FlipHorizontal, FlipVertical, Padding, ParagraphIndent, OverflowBehavior, width,
                UnderlineStyle, StrikethroughStyle, Baseline, BaselineLevel, BaselineScale, BaselineOffset, DecorationColor, FeatureSettings,
                FontPalette, TextDirection);
            CopyPaintTo(placed);
            placed.RasterText = character;
            placed.CharacterPlacements = null;
            yield return placed;
        }
    }

    internal override OfficeDrawingElement CloneElement() => Clone();

    private static int DefaultBaselineLevel(OfficeTextBaseline baseline) => baseline switch {
        OfficeTextBaseline.Superscript => 1,
        OfficeTextBaseline.Subscript => -1,
        _ => 0
    };

    private static void ValidateFiniteNonNegative(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0D) {
            throw new ArgumentOutOfRangeException(paramName, "Drawing text coordinates must be finite non-negative numbers.");
        }
    }

    private static void ValidateFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(paramName, "Drawing text rotation values must be finite numbers.");
        }
    }

    private static void ValidatePositiveFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0D) {
            throw new ArgumentOutOfRangeException(paramName, "Drawing text dimensions must be finite positive numbers.");
        }
    }
}
