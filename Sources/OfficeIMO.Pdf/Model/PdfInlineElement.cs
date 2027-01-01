using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Base class for a visual that participates in rich-paragraph wrapping.
/// </summary>
public abstract class PdfInlineElement {
    /// <summary>Intrinsic width of the inline element in points. Flexible rules resolve their zero intrinsic width during wrapping.</summary>
    public global::OfficeIMO.OfficeLength Width { get; }

    /// <summary>Height of the inline element in points.</summary>
    public global::OfficeIMO.OfficeLength Height { get; }

    /// <summary>Vertical offset of the element bottom from the text baseline, in points.</summary>
    public global::OfficeIMO.OfficeLength BaselineOffset { get; }

    /// <summary>Space the line keeps above the element, in points, such as an imported picture's effect extent.</summary>
    internal double SpaceAbove { get; init; }

    /// <summary>
    /// The leading the line keeps below the text baseline, in points, such as that of an imported line that holds only
    /// pictures. It can reach past the end of a page, like the leading of a line of text.
    /// </summary>
    internal double LeadingBelow { get; init; }

    /// <summary>
    /// The leading below the text baseline, in points, of a line that ends with this element, or with spaces after it, because what
    /// follows does not fit, when no text shares that line. Null when only such spaces give the line their leading.
    /// </summary>
    internal double? LeadingWhenWrapped { get; init; }

    /// <summary>The height the element takes above the text baseline, in points.</summary>
    internal double LineAscent => BaselineOffset.ToPoints() + Height.ToPoints() + SpaceAbove;

    /// <summary>Alternative text used when the element is emitted into a tagged document.</summary>
    public string? AltText { get; }

    private protected PdfInlineElement(global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeLength baselineOffset, string? altText)
        : this(width, height, baselineOffset, altText, flexibleWidth: false) { }

    private protected PdfInlineElement(global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeLength baselineOffset, string? altText, bool flexibleWidth) {
        if (!flexibleWidth || width.ToPoints() != 0D) Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        if (double.IsNaN(baselineOffset.ToPoints()) || double.IsInfinity(baselineOffset.ToPoints())) {
            throw new ArgumentException("Inline element baseline offset must be finite.", nameof(baselineOffset));
        }

        if (altText != null) {
            Guard.NotNullOrWhiteSpace(altText, nameof(altText));
        }

        Width = width;
        Height = height;
        BaselineOffset = baselineOffset;
        AltText = altText;
    }
}

/// <summary>How the strike of a run crosses a picture in it.</summary>
[Flags]
internal enum PdfInlineImageStrike {
    /// <summary>The picture is not struck.</summary>
    None = 0,
    /// <summary>Where the strike crosses the text beside the picture.</summary>
    Text = 1,
    /// <summary>Through the middle of the picture.</summary>
    Middle = 2,
    /// <summary>A bar through the middle of the picture, in front of it.</summary>
    Bar = 4,
    /// <summary>The strike lies behind the picture.</summary>
    Behind = 8
}

/// <summary>
/// Raster image that flows between text runs as one indivisible inline element.
/// </summary>
public sealed class PdfInlineImage : PdfInlineElement {
    internal ImageBlock Block { get; }
    internal int TableTextRotation { get; }
    /// <summary>Imported flow pictures and drawings retain their authored frame beyond paragraph bounds.</summary>
    internal bool AllowFrameOverflow { get; init; }
    /// <summary>Clips imported exact-height picture paint to its paragraph fragment without changing frame admission.</summary>
    internal bool ClipToParagraphFragment { get; init; }
    /// <summary>Whether the picture may reach out of the top of an exact line that is lower, over the text above it.</summary>
    internal bool PaintsAboveExactLine { get; init; }
    /// <summary>Whether the picture hangs down from the top of an exact line, over what follows, instead of standing on its baseline.</summary>
    internal bool HangsFromExactLine { get; init; }
    /// <summary>The readable text of an equation this drawing sets: it is what extraction returns, and tags the drawing as a formula.</summary>
    internal string? EquationText { get; init; }
    /// <summary>The character a drawing stands for in the text. It is written with the drawing as invisible, searchable text.</summary>
    internal string? SearchableText { get; init; }
    /// <summary>The whole equation this drawing is a part of; parts set in turn are tagged as one formula.</summary>
    internal PdfInlineEquation? EquationSource { get; init; }
    /// <summary>Where a click on the drawing leads: an address or a named destination of the document, and what the link is called.</summary>
    internal (string? Uri, string? DestinationName, string? Contents) Link { get; init; }
    /// <summary>Blocks laid out over the drawing, measured from its upper left corner, such as the text of an imported text box.</summary>
    internal PdfCanvasFlowItem? FrameContent { get; init; }
    /// <summary>White space at the end of the frame, in points, that may hang past the end of the line.</summary>
    internal double HangingSpace { get; init; }
    /// <summary>What the frame shows instead of its drawing, in points from the frame's top left corner: shapes with laid-out text.</summary>
    internal PdfCanvasBlock? Canvas { get; init; }
    /// <summary>How the strike of the run crosses the picture.</summary>
    internal PdfInlineImageStrike StrikePlacement { get; private init; } = PdfInlineImageStrike.Text;

    /// <summary>Returns the picture with another way to take the strike of its run.</summary>
    internal PdfInlineImage WithStrike(PdfInlineImageStrike placement) =>
        placement == StrikePlacement ? this : new(this, Width, Height) { FrameMargin = FrameMargin, StrikePlacement = placement };

    /// <summary>Space the frame keeps around the picture, in points, as part of its advance and height.</summary>
    internal (double Left, double Top, double Right, double Bottom) FrameMargin { get; private init; }

    /// <summary>
    /// Keeps space around the picture inside its line, the way an imported drawing's effect extent does. A picture
    /// turned on its side has a negative margin where its frame is shorter than the unturned picture.
    /// </summary>
    internal PdfInlineImage WithFrameMargin(double left, double top, double right, double bottom = 0D) =>
        left == 0D && top == 0D && right == 0D && bottom == 0D ? this : new PdfInlineImage(this,
            global::OfficeIMO.OfficeLength.Points(Width.ToPoints() + left + right),
            global::OfficeIMO.OfficeLength.Points(Height.ToPoints() + top + bottom)) { FrameMargin = (left, top, right, bottom) };

    private PdfInlineImage(PdfInlineImage source, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height)
        : base(width, height, source.BaselineOffset, source.AltText) {
        Block = source.Block;
        Fit = source.Fit;
        _drawing = source._drawing;
        AllowFrameOverflow = source.AllowFrameOverflow;
        ClipToParagraphFragment = source.ClipToParagraphFragment;
        PaintsAboveExactLine = source.PaintsAboveExactLine;
        HangsFromExactLine = source.HangsFromExactLine;
        EquationText = source.EquationText;
        SearchableText = source.SearchableText;
        EquationSource = source.EquationSource;
        Link = source.Link;
        HangingSpace = source.HangingSpace;
        FrameContent = source.FrameContent;
        SpaceAbove = source.SpaceAbove;
        LeadingBelow = source.LeadingBelow;
        LeadingWhenWrapped = source.LeadingWhenWrapped;
        StrikePlacement = source.StrikePlacement;
        Canvas = source.Canvas;
    }

    /// <summary>Projects the inline frame onto turned text axes without decoding or changing the image payload.</summary>
    internal PdfInlineImage ForTableTextRotation(int rotation) => rotation == 0 ? this : new PdfInlineImage(this, rotation);

    private PdfInlineImage(PdfInlineImage source, int rotation)
        : base(global::OfficeIMO.OfficeLength.Points(source.Height.ToPoints() - source.FrameMargin.Top - source.FrameMargin.Bottom),
            global::OfficeIMO.OfficeLength.Points(source.Width.ToPoints() - source.FrameMargin.Left - source.FrameMargin.Right),
            source.BaselineOffset, source.AltText) {
        Block = source.Block;
        Fit = source.Fit;
        TableTextRotation = rotation;
        PaintsAboveExactLine = source.PaintsAboveExactLine;
        HangsFromExactLine = source.HangsFromExactLine;
        AllowFrameOverflow = source.AllowFrameOverflow;
        ClipToParagraphFragment = source.ClipToParagraphFragment;
        EquationText = source.EquationText;
        SearchableText = source.SearchableText;
        EquationSource = source.EquationSource;
        Link = source.Link;
        HangingSpace = source.HangingSpace;
        SpaceAbove = source.SpaceAbove;
        LeadingBelow = source.LeadingBelow;
        LeadingWhenWrapped = source.LeadingWhenWrapped;
        StrikePlacement = source.StrikePlacement;
        Canvas = source.Canvas;
    }

    /// <summary>Image fitting mode inside the requested inline frame.</summary>
    public OfficeImageFit Fit { get; }

    /// <summary>Creates an inline image from first-party supported image bytes.</summary>
    public PdfInlineImage(
        byte[] imageBytes,
        global::OfficeIMO.OfficeLength width,
        global::OfficeIMO.OfficeLength height,
        string? altText = null,
        OfficeImageFit fit = OfficeImageFit.Contain,
        global::OfficeIMO.OfficeLength baselineOffset = default)
        : this(imageBytes, width, height, new PdfImageStyle {
            Fit = fit,
            AltText = altText
        }, baselineOffset) {
    }

    /// <summary>Creates an inline image with source crop, rotation, mirrors and alternate text from a reusable image style.</summary>
    /// <remarks>The style is copied. Width and height describe the authored inline frame; rotation does not enlarge the line box.</remarks>
    public PdfInlineImage(byte[] imageBytes, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfImageStyle style, global::OfficeIMO.OfficeLength baselineOffset)
        : this(imageBytes, width, height, style, baselineOffset, linkUri: null) {
    }

    internal PdfInlineImage(byte[] imageBytes, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height,
        PdfImageStyle style, global::OfficeIMO.OfficeLength baselineOffset, string? linkUri)
        : this(PdfDocument.PrepareImageKeepingSvg(imageBytes), width, height, style, baselineOffset, linkUri) { }

    internal PdfInlineImage(PdfDocument.PreparedImage prepared, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height,
        PdfImageStyle style, global::OfficeIMO.OfficeLength baselineOffset, string? linkUri)
        : base(width, height, baselineOffset, style?.AltText) {
        Guard.NotNull(style, nameof(style));
        PdfImageStyle imageStyle = style!;
        PdfDocument.ValidateImageStyleForBox(imageStyle, width.ToPoints(), height.ToPoints(), nameof(style));
        PdfDocument.ValidateImageFitDimensions(prepared.Info, imageStyle.Fit, nameof(style));
        Block = new ImageBlock(
            prepared.Data,
            width.ToPoints(),
            height.ToPoints(),
            prepared.Info,
            imageStyle,
            linkUri: linkUri,
            linkContents: linkUri == null ? null : AltText,
            useDataSnapshot: true,
            preparedStream: prepared.PreparedStream,
            svgDrawing: prepared.SvgDrawing);
        Fit = imageStyle.Fit;
    }

    /// <summary>Creates an inline vector drawing, such as a chart or a shape, that flows between text runs like a picture.</summary>
    /// <remarks>
    /// The drawing is copied and scaled to fill the inline frame. It is written as vector content, as an SVG picture is.
    /// A frame wider than the line it lands on is scaled down proportionally to the line width.
    /// </remarks>
    public PdfInlineImage(OfficeDrawing drawing, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height,
        string? altText, global::OfficeIMO.OfficeLength baselineOffset)
        : base(width, height, baselineOffset, altText) {
        Guard.NotNull(drawing, nameof(drawing));
        if (!(drawing.Width > 0D) || !(drawing.Height > 0D)) {
            throw new ArgumentException("An inline drawing needs a positive width and height.", nameof(drawing));
        }

        double frameWidth = width.ToPoints(), frameHeight = height.ToPoints();
        PdfImageStyle style = new() { Fit = OfficeImageFit.Stretch, AltText = altText };
        PdfDocument.ValidateImageStyleForBox(style, frameWidth, frameHeight, nameof(width));
        OfficeDrawing snapshot = drawing.Clone();
        OfficeImageInfo info = new(OfficeImageFormat.Svg,
            Math.Max(1, (int)Math.Ceiling(snapshot.Width)), Math.Max(1, (int)Math.Ceiling(snapshot.Height)));
        Block = new ImageBlock(snapshot, frameWidth, frameHeight, info, style);
        Fit = style.Fit;
        _drawing = snapshot;
    }

    private readonly OfficeDrawing? _drawing;

    /// <summary>
    /// A drawing frame wider than <paramref name="maxWidth"/>, scaled down proportionally to it; other images, and
    /// drawings that fit or may pass the end of the line, are returned unchanged.
    /// </summary>
    internal PdfInlineImage FitDrawingToWidth(double maxWidth) {
        double width = Width.ToPoints();
        if (_drawing == null || AllowFrameOverflow || !(maxWidth > 0D) || width <= maxWidth + 0.001D) return this;
        double scale = maxWidth / width;
        var margin = FrameMargin;
        return new PdfInlineImage(_drawing, global::OfficeIMO.OfficeLength.Points(maxWidth - (margin.Left + margin.Right) * scale),
            global::OfficeIMO.OfficeLength.Points((Height.ToPoints() - margin.Top - margin.Bottom) * scale), AltText,
            global::OfficeIMO.OfficeLength.Points(BaselineOffset.ToPoints() * scale)) {
            ClipToParagraphFragment = ClipToParagraphFragment,
            EquationText = EquationText,
            SearchableText = SearchableText,
            EquationSource = EquationSource,
            Link = Link,
            HangingSpace = HangingSpace * scale,
            SpaceAbove = SpaceAbove * scale,
            LeadingBelow = LeadingBelow * scale,
            LeadingWhenWrapped = LeadingWhenWrapped * scale
        }.WithFrameMargin(margin.Left * scale, margin.Top * scale, margin.Right * scale, margin.Bottom * scale);
    }
}

/// <summary>
/// Fixed-size filled and/or bordered box that flows between text runs.
/// </summary>
public sealed class PdfInlineBox : PdfInlineElement {
    // Imported text spacers belong to the adjacent word when finding the
    // minimum automatic table width; ordinary inline visuals can wrap alone.
    internal bool IsTextSpacer { get; set; }

    // Resolved flexible rules paint a narrow band but retain the surrounding
    // run's font baseline and line-box policy.
    internal bool UsesRunTextMetrics => SourceRule != null;
    internal PdfInlineRule? SourceRule { get; private set; }

    internal static PdfInlineBox FromRule(PdfInlineRule rule, double width) =>
        new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(width), rule.Height, width > 0D ? rule.Color : null,
            null, global::OfficeIMO.OfficeLength.Points(0D), null, rule.BaselineOffset, flexibleWidth: true) { SourceRule = rule };

    /// <summary>Optional fill color.</summary>
    public global::OfficeIMO.OfficeColor? Background { get; }

    /// <summary>Optional border color.</summary>
    public global::OfficeIMO.OfficeColor? BorderColor { get; }

    /// <summary>Border width in points.</summary>
    public global::OfficeIMO.OfficeLength BorderWidth { get; }

    /// <summary>Creates a fixed-size inline box.</summary>
    public PdfInlineBox(
        global::OfficeIMO.OfficeLength width,
        global::OfficeIMO.OfficeLength height,
        global::OfficeIMO.OfficeColor? background = null,
        global::OfficeIMO.OfficeColor? borderColor = null,
        global::OfficeIMO.OfficeLength? borderWidth = null,
        string? altText = null,
        global::OfficeIMO.OfficeLength baselineOffset = default)
        : this(width, height, background, borderColor, (borderWidth ?? global::OfficeIMO.OfficeLength.Points(0.5D)), altText, baselineOffset, flexibleWidth: false) { }

    private PdfInlineBox(global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeColor? background, global::OfficeIMO.OfficeColor? borderColor,
        global::OfficeIMO.OfficeLength borderWidth, string? altText, global::OfficeIMO.OfficeLength baselineOffset, bool flexibleWidth)
        : base(width, height, baselineOffset, altText, flexibleWidth) {
        if (borderWidth.ToPoints() < 0D || double.IsNaN(borderWidth.ToPoints()) || double.IsInfinity(borderWidth.ToPoints())) {
            throw new ArgumentException("Inline box border width must be a non-negative finite value.", nameof(borderWidth));
        }

        Background = background;
        BorderColor = borderColor;
        BorderWidth = borderWidth;
    }
}

/// <summary>Identifies one source equation by reference across the drawings it wraps into.</summary>
internal sealed class PdfInlineEquation {
    internal PdfInlineEquation(string text) => Text = text;
    internal string Text { get; }
}
