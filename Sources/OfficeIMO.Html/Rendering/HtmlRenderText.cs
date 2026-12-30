using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Positioned text segment retained as text for image and PDF backends.
/// </summary>
public sealed class HtmlRenderText : HtmlRenderVisual {
    internal HtmlRenderText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeFontInfo font,
        OfficeColor color,
        OfficeAlignment alignment,
        double lineHeight,
        int paintOrder,
        string? linkUri = null,
        string? source = null,
        string? semanticRole = null,
        double? layoutY = null,
        int? semanticNodeId = null,
        bool bidiVisualOrderResolved = false)
        : this(text, x, y, width, height, font, color, alignment, lineHeight, paintOrder,
            linkUri, source, semanticRole, layoutY, semanticNodeId, null, bidiVisualOrderResolved, null, null,
            OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal) {
    }

    internal HtmlRenderText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeFontInfo font,
        OfficeColor color,
        OfficeAlignment alignment,
        double lineHeight,
        int paintOrder,
        string? linkUri,
        string? source,
        string? semanticRole,
        double? layoutY,
        int? semanticNodeId,
        double? textAdvanceWidth,
        bool bidiVisualOrderResolved,
        int? semanticFragmentOrder,
        int? logicalTextOrder)
        : this(text, x, y, width, height, font, color, alignment, lineHeight, paintOrder,
            linkUri, source, semanticRole, layoutY, semanticNodeId, textAdvanceWidth, bidiVisualOrderResolved,
            semanticFragmentOrder, logicalTextOrder, OfficeTextDecorationStyle.None,
            OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal) {
    }

    internal HtmlRenderText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeFontInfo font,
        OfficeColor color,
        OfficeAlignment alignment,
        double lineHeight,
        int paintOrder,
        string? linkUri,
        string? source,
        string? semanticRole,
        double? layoutY,
        int? semanticNodeId,
        double? textAdvanceWidth,
        bool bidiVisualOrderResolved = false,
        int? semanticFragmentOrder = null,
        int? logicalTextOrder = null,
        OfficeTextDecorationStyle underlineStyle = OfficeTextDecorationStyle.None,
        OfficeTextDecorationStyle strikethroughStyle = OfficeTextDecorationStyle.None,
        OfficeTextBaseline baseline = OfficeTextBaseline.Normal,
        int baselineLevel = 0,
        double baselineScale = 1D,
        double baselineOffset = 0D,
        double? textPaintWidth = null,
        OfficeColor? decorationColor = null,
        OfficeTextFeatureSettings? featureSettings = null,
        string? fontPalette = null,
        double? layoutHeight = null,
        OfficeFontFaceDescriptor? fontDescriptor = null,
        double paintTopOverflow = 0D,
        bool paintOnly = false,
        HtmlRenderRectangle? linkBounds = null,
        bool ordinaryLineCarrier = false,
        bool? estimatedFontMetrics = null)
        : base(HtmlRenderVisualKind.Text, x, y, width, height, paintOrder, linkUri, source, layoutY, layoutHeight) {
        if (textAdvanceWidth.HasValue && (double.IsNaN(textAdvanceWidth.Value) || double.IsInfinity(textAdvanceWidth.Value))) {
            throw new ArgumentOutOfRangeException(nameof(textAdvanceWidth));
        }
        if (textPaintWidth.HasValue &&
            (double.IsNaN(textPaintWidth.Value) || double.IsInfinity(textPaintWidth.Value) || textPaintWidth.Value < 0D)) {
            throw new ArgumentOutOfRangeException(nameof(textPaintWidth));
        }
        if (paintTopOverflow < 0D || double.IsNaN(paintTopOverflow) || double.IsInfinity(paintTopOverflow)) {
            throw new ArgumentOutOfRangeException(nameof(paintTopOverflow));
        }
        _linkBounds = linkBounds;
        EstimatedFontMetrics = estimatedFontMetrics;
        _values = new ResolvedValues(
            text ?? throw new ArgumentNullException(nameof(text)),
            semanticNodeId,
            semanticFragmentOrder,
            logicalTextOrder,
            textAdvanceWidth,
            textPaintWidth);
        _style = TextStyle.Share(new TextStyle(
            font,
            fontDescriptor ?? OfficeFontFaceDescriptor.FromStyle(font.Style),
            color,
            alignment,
            lineHeight,
            semanticRole,
            bidiVisualOrderResolved,
            underlineStyle != OfficeTextDecorationStyle.None
                ? underlineStyle
                : font.IsUnderline ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None,
            strikethroughStyle != OfficeTextDecorationStyle.None
                ? strikethroughStyle
                : font.IsStrikethrough ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None,
            decorationColor ?? color,
            featureSettings ?? OfficeTextFeatureSettings.Default,
            string.IsNullOrWhiteSpace(fontPalette) ? "normal" : fontPalette!,
            baseline,
            baselineLevel != 0
                ? baselineLevel
                : baseline == OfficeTextBaseline.Superscript ? 1
                : baseline == OfficeTextBaseline.Subscript ? -1 : 0,
            baselineScale,
            baselineOffset,
            paintTopOverflow,
            paintOnly,
            ordinaryLineCarrier));
    }

    // Placement copies a text visual several times. Copies differ only in position and paint order, so
    // they share everything the layout resolved for the text.
    private readonly ResolvedValues _values;
    private TextStyle _style;

    private sealed record ResolvedValues(
        string Text,
        int? SemanticNodeId,
        int? SemanticFragmentOrder,
        int? LogicalTextOrder,
        double? TextAdvanceWidth,
        double? TextPaintWidth);

    /// <summary>Resolved values that most text of a document repeats, such as every cell of a table.</summary>
    private sealed record TextStyle(
        OfficeFontInfo Font,
        OfficeFontFaceDescriptor FontDescriptor,
        OfficeColor Color,
        OfficeAlignment Alignment,
        double LineHeight,
        string? SemanticRole,
        bool BidiVisualOrderResolved,
        OfficeTextDecorationStyle UnderlineStyle,
        OfficeTextDecorationStyle StrikethroughStyle,
        OfficeColor DecorationColor,
        OfficeTextFeatureSettings FeatureSettings,
        string FontPalette,
        OfficeTextBaseline Baseline,
        int BaselineLevel,
        double BaselineScale,
        double BaselineOffset,
        double PaintTopOverflow,
        bool IsPaintOnly,
        bool UsesOrdinaryLineCarrier,
        HtmlRenderTextOutline? Outline = null,
        OfficeFontStyle UnsynthesizedStyles = OfficeFontStyle.Regular) {
        // A few recent styles are enough to share those of the text around a visual.
        [ThreadStatic]
        private static TextStyle?[]? t_recent;

        internal static TextStyle Share(TextStyle style) {
            TextStyle?[] recent = t_recent ??= new TextStyle?[16];
            ref TextStyle? slot = ref recent[style.GetHashCode() & 15];
            return style.Equals(slot) ? slot! : slot = style;
        }
    }

    /// <summary>Glyph stroke; the fill is <see cref="Color"/>, which is transparent for text that is only outlined.</summary>
    internal HtmlRenderTextOutline? Outline => _style.Outline;

    /// <summary>One layer of text whose stroke is painted before its fill: the stroke alone, or the fill for null.</summary>
    internal HtmlRenderText WithOutlineOnly(HtmlRenderTextOutline? outline) {
        var layer = new HtmlRenderText(this, WrappedLines, PreparedShaping);
        layer._style = _style with {
            Outline = outline == null ? null : outline with { BeforeFill = false },
            Color = outline == null ? Color : OfficeColor.Transparent,
            UnderlineStyle = outline == null ? UnderlineStyle : OfficeTextDecorationStyle.None,
            StrikethroughStyle = outline == null ? StrikethroughStyle : OfficeTextDecorationStyle.None
        };
        return CopyStackingContextTo(layer);
    }

    /// <summary>Plain filled text at the same place, without a stroke.</summary>
    internal HtmlRenderText WithFill(OfficeColor color) {
        var filled = new HtmlRenderText(this, WrappedLines, PreparedShaping);
        filled._style = _style with { Outline = null, Color = color };
        return CopyStackingContextTo(filled);
    }

    internal HtmlRenderText MapColors(Func<OfficeColor, OfficeColor> map) {
        var mapped = new HtmlRenderText(this, WrappedLines, PreparedShaping);
        mapped._style = _style with {
            Color = map(Color),
            DecorationColor = map(DecorationColor),
            Outline = Outline is { } outline ? outline with { Color = map(outline.Color) } : null
        };
        return CopyStackingContextTo(mapped);
    }

    /// <summary>Adds the stroke to a visual its creator has not shared yet.</summary>
    internal HtmlRenderText SetOutline(HtmlRenderTextOutline? outline) {
        if (!ReferenceEquals(outline, _style.Outline)) _style = _style with { Outline = outline };
        return this;
    }

    // What browsers give a face that has no bold or italic one: a weight, as a part of the font size, half of it on each
    // side of the outline, and a slant around the baseline.
    internal const double SyntheticBoldWeight = 1D / 32D;
    internal const double SyntheticItalicShear = 0.25D;

    /// <summary>The bold and italic styles that must not be imitated when the font has no face for them.</summary>
    internal OfficeFontStyle UnsynthesizedStyles => _style.UnsynthesizedStyles;

    /// <summary>Takes the styles that must not be imitated off a font for a drawing, which imitates every missing one.</summary>
    internal static OfficeFontInfo GetDrawingFont(OfficeFontInfo font, OfficeFontStyle unsynthesizedStyles, string text,
        OfficeFontFaceDescriptor descriptor, OfficeFontFaceCollection fonts) =>
        unsynthesizedStyles != OfficeFontStyle.Regular && fonts.TryResolveFaceForText(text, font.FamilyName, out OfficeFontFace? face, descriptor) && face != null
            ? font.WithStyle(font.Style & ~(unsynthesizedStyles & ~face.Style)) : font;

    /// <summary>Forbids to imitate styles in a visual its creator has not shared yet.</summary>
    internal HtmlRenderText SetUnsynthesizedStyles(OfficeFontStyle styles) {
        if (styles != _style.UnsynthesizedStyles) _style = _style with { UnsynthesizedStyles = styles };
        return this;
    }

    /// <summary>Text content represented by this visual segment.</summary>
    public string Text => _values.Text;

    /// <summary>Resolved font family, size, and compatibility style flags.</summary>
    public OfficeFontInfo Font => _style.Font;

    /// <summary>Resolved CSS face weight, stretch, and slant requested for this text.</summary>
    public OfficeFontFaceDescriptor FontDescriptor => _style.FontDescriptor;

    /// <summary>Resolved text color.</summary>
    public OfficeColor Color => _style.Color;

    /// <summary>Resolved horizontal text alignment.</summary>
    public OfficeAlignment Alignment => _style.Alignment;

    /// <summary>Resolved line height in CSS pixels.</summary>
    public double LineHeight => _style.LineHeight;

    // Positioned paint adapters require a positive carrier even when CSS keeps
    // a legal zero line metric. The adapter never uses this to advance HTML flow.
    internal double PaintLineHeight => LineHeight == 0D ? 0.01D : LineHeight;

    /// <summary>Optional semantic role such as heading, paragraph, or list item.</summary>
    public string? SemanticRole => _style.SemanticRole;

    /// <summary>Stable operation-scoped semantic node identifier shared by fragments from the same source element.</summary>
    public int? SemanticNodeId => _values.SemanticNodeId;

    internal int? SemanticFragmentOrder => _values.SemanticFragmentOrder;

    internal int? LogicalTextOrder => _values.LogicalTextOrder;

    /// <summary>Resolved signed glyph advance for positioned inline text, distinct from its non-negative clipping frame.</summary>
    public double? TextAdvanceWidth => _values.TextAdvanceWidth;

    /// <summary>Measured glyph-paint width before CSS letter and word spacing are added to the positioned advance.</summary>
    public double? TextPaintWidth => _values.TextPaintWidth;

    /// <summary>Resolved CSS underline pattern.</summary>
    public OfficeTextDecorationStyle UnderlineStyle => _style.UnderlineStyle;

    /// <summary>Resolved CSS strikethrough pattern.</summary>
    public OfficeTextDecorationStyle StrikethroughStyle => _style.StrikethroughStyle;

    /// <summary>Resolved CSS color used to paint underlines and strikethroughs.</summary>
    public OfficeColor DecorationColor => _style.DecorationColor;

    /// <summary>Resolved OpenType feature selections for this text run.</summary>
    public OfficeTextFeatureSettings FeatureSettings => _style.FeatureSettings;

    /// <summary>Resolved CSS font-palette value.</summary>
    public string FontPalette => _style.FontPalette;

    /// <summary>Resolved CSS script baseline.</summary>
    public OfficeTextBaseline Baseline => _style.Baseline;

    /// <summary>Resolved cumulative CSS script nesting level.</summary>
    public int BaselineLevel => _style.BaselineLevel;

    /// <summary>Resolved cumulative CSS script font-size scale.</summary>
    public double BaselineScale => _style.BaselineScale;

    /// <summary>Resolved cumulative CSS baseline displacement in layout units; negative values raise text.</summary>
    public double BaselineOffset => _style.BaselineOffset;

    // Selected face ascent can extend above the one-em baseline anchor used by positioned text.
    internal double PaintTopOverflow => _style.PaintTopOverflow;

    // Linked glyph paint and advance exclude paint-frame tolerance and extra line leading.
    internal HtmlRenderRectangle? LinkBounds => (HtmlRenderRectangle?)_linkBounds;

    // Boxed: the rectangle is large and few texts are links.
    private readonly object? _linkBounds;

    private HtmlRenderRectangle? TranslateLinkBounds(double x, double y) =>
        LinkBounds is HtmlRenderRectangle bounds
            ? new HtmlRenderRectangle(bounds.X + x, bounds.Y + y, bounds.Width, bounds.Height)
            : null;

    /// <summary>Shadow clones paint text but do not contribute to scrollable layout overflow.</summary>
    internal bool IsPaintOnly => _style.IsPaintOnly;

    /// <summary>Layout admitted selected normal face metrics for this unshifted ordinary text carrier.</summary>
    internal bool UsesOrdinaryLineCarrier => _style.UsesOrdinaryLineCarrier;

    internal HtmlRenderText ResolveBaselineForPainting() =>
        Baseline == OfficeTextBaseline.Normal && BaselineScale == 1D && BaselineOffset == 0D
            ? this
            : new HtmlRenderText(Text, X, Y + BaselineOffset, Width, Height,
                Font.WithSize(Font.Size * BaselineScale), Color, Alignment, LineHeight, PaintOrder,
                LinkUri, Source, SemanticRole, LayoutY, SemanticNodeId, TextAdvanceWidth,
                _style.BidiVisualOrderResolved, SemanticFragmentOrder, LogicalTextOrder,
                UnderlineStyle, StrikethroughStyle, OfficeTextBaseline.Normal, 0, 1D, 0D,
                TextPaintWidth, DecorationColor, FeatureSettings, FontPalette, LayoutHeight, FontDescriptor,
                PaintTopOverflow, IsPaintOnly, LinkBounds, UsesOrdinaryLineCarrier, EstimatedFontMetrics)
                .SetOutline(Outline).SetUnsynthesizedStyles(UnsynthesizedStyles).WithPreparedShaping(PreparedShaping).WithWrappedLines(WrappedLines);

    // Generated margin frames retain their complete text in the scene. Both
    // painting adapters consume the same measured lines instead of rewrapping.
    internal IReadOnlyList<OfficeTextLine>? WrappedLines { get; }

    private HtmlRenderText(HtmlRenderText source, IReadOnlyList<OfficeTextLine>? wrappedLines,
        OfficePreparedTextShaping? preparedShaping, bool? estimatedFontMetrics = null)
        : this(source, source.X, source.Y, source.PaintOrder, source.LayoutY, source.LinkBounds) {
        EstimatedFontMetrics = estimatedFontMetrics ?? source.EstimatedFontMetrics;
        SemanticSourceOrder = source.SemanticSourceOrder;
        WrappedLines = wrappedLines;
        PreparedShaping = preparedShaping;
    }

    /// <summary>Width-estimate provenance frozen before later frame fonts can change the collection.</summary>
    internal bool? EstimatedFontMetrics { get; private set; }

    internal HtmlRenderText WithEstimatedFontMetrics(bool estimated) => EstimatedFontMetrics == estimated
        ? this : CopyStackingContextTo(new HtmlRenderText(this, WrappedLines, PreparedShaping, estimated));

    /// <summary>Records provenance on a visual its creator has not shared yet, instead of copying it.</summary>
    internal HtmlRenderText FreezeEstimatedFontMetrics(bool estimated) {
        if (EstimatedFontMetrics.HasValue) throw new InvalidOperationException("Font metric provenance is already recorded.");
        EstimatedFontMetrics = estimated;
        return this;
    }

    /// <summary>Exact selected font and visual glyphs admitted during inline layout.</summary>
    internal OfficePreparedTextShaping? PreparedShaping { get; }

    /// <summary>Retains a complete cluster-safe slice without changing its logical text.</summary>
    internal HtmlRenderText WithPreparedShaping(OfficePreparedTextShaping? preparedShaping) {
        if (ReferenceEquals(PreparedShaping, preparedShaping)) return this;
        if (preparedShaping != null) {
            if (!string.Equals(Text, preparedShaping.Text, StringComparison.Ordinal))
                throw new ArgumentException("Prepared glyphs must represent this visual's exact logical text.", nameof(preparedShaping));
            if (WrappedLines != null)
                throw new InvalidOperationException("Wrapped text requires an explicit prepared slice for each paint fragment.");
        }
        return CopyStackingContextTo(new HtmlRenderText(this, WrappedLines, preparedShaping));
    }

    /// <summary>Requests the same face under another family name, keeping glyphs already prepared for it.</summary>
    internal HtmlRenderText WithFontFamily(string family) =>
        CopyStackingContextTo(new HtmlRenderText(this, _style with { Font = Font.WithFamilyName(family) }));

    private HtmlRenderText(HtmlRenderText source, TextStyle style)
        : this(source, source.X, source.Y, source.PaintOrder, source.LayoutY, source.LinkBounds) => _style = style;

    internal HtmlRenderText WithWrappedLines(IReadOnlyList<OfficeTextLine>? lines) {
        if (lines == null) return this;
        // OfficeTextLine has no source offsets. Reflow needs explicit complete
        // cluster slices; silently dropping a retained result would reshape it.
        if (PreparedShaping != null)
            throw new InvalidOperationException("Wrapped text requires an explicit prepared slice for each paint fragment.");
        return new HtmlRenderText(this, lines, preparedShaping: null);
    }

    internal IEnumerable<HtmlRenderText> GetWrappedPaintFragments() {
        if (WrappedLines == null) {
            yield return this;
            yield break;
        }
        // The complete frame retains the selected face's ink carrier; CSS leading
        // controls only the distance between lines, including a legal zero advance.
        double linePaintHeight = Math.Max(0.01D, Height - (WrappedLines.Count - 1) * LineHeight);
        for (int index = 0; index < WrappedLines.Count; index++) {
            double offsetY = index * LineHeight;
            OfficeTextLine line = WrappedLines[index];
            if (line.Text.Length == 0) continue;
            double availableWidth = Width - line.OffsetX;
            double alignmentOffset = Alignment == OfficeAlignment.Center ? (availableWidth - line.Width) / 2D
                : Alignment == OfficeAlignment.Right ? availableWidth - line.Width : 0D;
            // Position each already-measured line once. Backend frame tolerance
            // must not apply center/right alignment a second time.
            yield return new HtmlRenderText(line.Text, X + line.OffsetX + alignmentOffset, Y + offsetY,
                Math.Max(0.01D, line.Width), linePaintHeight,
                Font, Color, OfficeAlignment.Left, LineHeight, PaintOrder, LinkUri, Source, SemanticRole,
                LayoutY + offsetY, SemanticNodeId, line.Width, BidiVisualOrderResolved,
                SemanticFragmentOrder, LogicalTextOrder, UnderlineStyle, StrikethroughStyle,
                Baseline, BaselineLevel, BaselineScale, BaselineOffset, null,
                DecorationColor, FeatureSettings, FontPalette, Math.Max(0.01D, LineHeight),
                FontDescriptor, PaintTopOverflow, IsPaintOnly, LinkBounds, UsesOrdinaryLineCarrier, EstimatedFontMetrics) { SemanticSourceOrder = SemanticSourceOrder }.SetOutline(Outline).SetUnsynthesizedStyles(UnsynthesizedStyles);
        }
    }

    internal bool BidiVisualOrderResolved => PreparedShaping != null || _style.BidiVisualOrderResolved;

    // RTL paragraph fragments already contain visual glyph order. The legacy
    // per-glyph Arabic path also carries contextual forms that must not be isolated again.
    // Latin text still needs normal font substitutions even inside a resolved paragraph.
    internal bool PreservesPaintedGlyphs => PreparedShaping != null
        || BidiVisualOrderResolved && OfficeTextElements.ContainsRightToLeft(Text)
        || Text.Length == 1 && !string.Equals(Text, OfficeArabicTextShaper.ToLogicalText(Text), StringComparison.Ordinal);

    internal override HtmlRenderVisual TranslateCore(double offsetX, double offsetY, int paintOrder) =>
        offsetX == 0D && offsetY == 0D && paintOrder == PaintOrder ? this :
        new HtmlRenderText(this, X + offsetX, Y + offsetY, paintOrder, LayoutY + offsetY, TranslateLinkBounds(offsetX, offsetY));

    internal override HtmlRenderVisual TranslatePaintCore(double offsetX, double offsetY, int paintOrder) =>
        offsetX == 0D && offsetY == 0D && paintOrder == PaintOrder ? this :
        new HtmlRenderText(this, X + offsetX, Y + offsetY, paintOrder, LayoutY, TranslateLinkBounds(offsetX, offsetY));

    internal override HtmlRenderVisual TranslateThrough(HtmlRenderOffset[] offsets, int paintOrder) {
        double x = X, y = Y, layoutY = LayoutY;
        HtmlRenderRectangle? linkBounds = LinkBounds;
        bool copied = false;
        foreach (HtmlRenderOffset offset in offsets) {
            // Each step returns the visual unchanged when it neither moves nor renumbers it.
            if (offset.IsZero && (copied ? paintOrder : PaintOrder) == paintOrder) continue;
            copied = true;
            x += offset.X;
            y += offset.Y;
            if (!offset.PaintOnly) layoutY += offset.Y;
            if (linkBounds is HtmlRenderRectangle bounds)
                linkBounds = new HtmlRenderRectangle(bounds.X + offset.X, bounds.Y + offset.Y, bounds.Width, bounds.Height);
        }
        return copied ? CopyStackingContextTo(new HtmlRenderText(this, x, y, paintOrder, layoutY, linkBounds)) : this;
    }

    // A position-only copy keeps every resolved text value, including prepared glyphs and wrapped lines.
    private HtmlRenderText(HtmlRenderText source, double x, double y, int paintOrder, double layoutY, HtmlRenderRectangle? linkBounds)
        : base(HtmlRenderVisualKind.Text, x, y, source.Width, source.Height, paintOrder, source.LinkUri, source.Source, layoutY, source.LayoutHeight) {
        _values = source._values;
        _style = source._style;
        _linkBounds = linkBounds;
        EstimatedFontMetrics = source.EstimatedFontMetrics;
        WrappedLines = source.WrappedLines;
        PreparedShaping = source.PreparedShaping;
    }

    internal override bool TryPack(HtmlRenderPackedVisuals.Writer writer) {
        PackCommon(writer);
        HtmlRenderRectangle? link = LinkBounds;
        writer.Structure(NullableFlag(_values.SemanticNodeId, 1) | NullableFlag(_values.SemanticFragmentOrder, 2)
            | NullableFlag(_values.LogicalTextOrder, 4) | NullableFlag(_values.TextAdvanceWidth, 8)
            | NullableFlag(_values.TextPaintWidth, 16) | (link.HasValue ? 32 : 0)
            | (EstimatedFontMetrics.HasValue ? 64 : 0) | (EstimatedFontMetrics == true ? 128 : 0));
        if (_values.SemanticNodeId is int node) writer.Id(node);
        if (_values.SemanticFragmentOrder is int fragment) writer.Id(fragment);
        if (_values.LogicalTextOrder is int order) writer.Id(order);
        if (_values.TextAdvanceWidth is double advance) writer.Number(advance);
        if (_values.TextPaintWidth is double paint) writer.Number(paint);
        if (link is HtmlRenderRectangle bounds) {
            writer.Number(bounds.X);
            writer.Number(bounds.Y);
            writer.Number(bounds.Width);
            writer.Number(bounds.Height);
        }
        writer.Object(_values.Text);
        writer.Object(writer.Shared(_style));
        writer.Object(WrappedLines);
        writer.Object(PreparedShaping);
        return true;
    }

    internal HtmlRenderText(HtmlRenderPackedVisuals.Reader reader) : base(HtmlRenderVisualKind.Text, reader) {
        int state = reader.Structure();
        int? node = (state & 1) != 0 ? reader.Id() : null;
        int? fragment = (state & 2) != 0 ? reader.Id() : null;
        int? order = (state & 4) != 0 ? reader.Id() : null;
        double? advance = (state & 8) != 0 ? reader.Number() : null;
        double? paint = (state & 16) != 0 ? reader.Number() : null;
        if ((state & 32) != 0) _linkBounds = new HtmlRenderRectangle(reader.Number(), reader.Number(), reader.Number(), reader.Number());
        if ((state & 64) != 0) EstimatedFontMetrics = (state & 128) != 0;
        _values = new ResolvedValues((string)reader.Object()!, node, fragment, order, advance, paint);
        _style = (TextStyle)reader.Object()!;
        WrappedLines = (IReadOnlyList<OfficeTextLine>?)reader.Object();
        PreparedShaping = (OfficePreparedTextShaping?)reader.Object();
    }
}
