namespace OfficeIMO.Pdf;

/// <summary>Text or image watermark for new and existing PDF pages.</summary>
/// <remarks>
/// <see cref="PdfDocumentStamper.Watermark(PdfWatermarkOptions, System.Threading.CancellationToken)"/>
/// draws it on existing pages as an editable watermark identified by <see cref="Id"/>, above or behind page content.
/// <see cref="PdfCreateOptions.Watermark"/> and the page builder draw it centered behind the content of new pages;
/// there <see cref="Id"/>, <see cref="BehindContent"/>, <see cref="Width"/> and <see cref="Height"/> of a text watermark
/// are not used, and <see cref="TargetPages"/>, <see cref="X"/>, <see cref="Y"/> and <see cref="PageShare"/> must stay unset.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfWatermarkOptions : IPdfOperationCancellation {
    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    private PdfCreateOptions? _renderingOptions;

    /// <summary>Stable identifier for this watermark. Reusing it revises the existing watermark; use a new identifier to add another.</summary>
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    /// <summary>Text to draw when <see cref="ImageBytes"/> is null.</summary>
    public string Text { get; set; } = "CONFIDENTIAL";

    /// <summary>Optional encoded image. When supplied, it replaces the text appearance.</summary>
    public byte[]? ImageBytes { get; set; }

    /// <summary>Target pages; null selects every page.</summary>
    public OfficePageSelector? TargetPages { get; set; }

    /// <summary>Nonnegative physical left offset on the visual page; null centers the rectangle horizontally.</summary>
    public global::OfficeIMO.OfficeLength? X { get; set; }

    /// <summary>Nonnegative physical top offset on the visual page; null centers the rectangle vertically.</summary>
    public global::OfficeIMO.OfficeLength? Y { get; set; }

    /// <summary>Physical unrotated rectangle width. Defaults to 360 points. A centered watermark shrinks to fit a narrower page.</summary>
    public global::OfficeIMO.OfficeLength Width { get; set; } = global::OfficeIMO.OfficeLength.Points(360D);

    /// <summary>Physical unrotated rectangle height. Defaults to 100 points.</summary>
    public global::OfficeIMO.OfficeLength Height { get; set; } = global::OfficeIMO.OfficeLength.Points(100D);

    /// <summary>
    /// Largest share of the page a centered watermark takes up, above 0 and up to 1. When set, the watermark is sized to the smallest
    /// target page and stays on it when rotated: text on one line of at least 6 points, an image in its own proportions.
    /// <see cref="Width"/>, <see cref="Height"/> and <see cref="FontSize"/> are then not used. The PDF stores the resulting size.
    /// </summary>
    public double? PageShare { get; set; }

    /// <summary>Clockwise rotation around the rectangle center, in degrees.</summary>
    public double Rotation { get; set; } = -35D;

    /// <summary>Opacity between zero and one, for either text or image content.</summary>
    public double Opacity { get; set; } = 0.35D;

    /// <summary>Draws the watermark beneath existing page content when true.</summary>
    public bool BehindContent { get; set; }

    /// <summary>Physical text size. Defaults to 42 points.</summary>
    public global::OfficeIMO.OfficeLength FontSize { get; set; } = global::OfficeIMO.OfficeLength.Points(42D);

    /// <summary>Standard text font.</summary>
    public PdfStandardFont Font { get; set; } = PdfStandardFont.HelveticaBold;

    /// <summary>Text color. Image pixels retain their own colors.</summary>
    public global::OfficeIMO.OfficeColor Color { get; set; } = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D);

    /// <summary>
    /// Optional rendering defaults used to draw the watermark on an existing page, for example embedded fonts for text the
    /// standard fonts can't write. Page size and margins come from the page. A watermark for new pages uses the document's own options.
    /// These settings aren't stored in the PDF: set them again when you revise a watermark read from it.
    /// </summary>
    public PdfCreateOptions? RenderingOptions {
        get => _renderingOptions?.Clone();
        set => _renderingOptions = value?.Clone();
    }

    internal PdfCreateOptions? RenderingOptionsSnapshot => _renderingOptions?.Clone();

    /// <summary>
    /// Creates an image watermark sized to the image as displayed, one point per pixel. EXIF orientations
    /// that turn the image a quarter turn swap its width and height.
    /// </summary>
    /// <exception cref="ArgumentException">The image format is not recognized.</exception>
    public static PdfWatermarkOptions FromImage(byte[] imageBytes) {
        Guard.NotNull(imageBytes, nameof(imageBytes));
        (int width, int height) = DisplayedImageSize(imageBytes);
        return new PdfWatermarkOptions {
            ImageBytes = imageBytes,
            Width = global::OfficeIMO.OfficeLength.Points(width),
            Height = global::OfficeIMO.OfficeLength.Points(height)
        };
    }

    internal static (int Width, int Height) DisplayedImageSize(byte[] imageBytes) {
        // Stored dimensions for every format; TIFF identification would otherwise apply its orientation first.
        if (!global::OfficeIMO.OfficeImageReader.TryIdentifyByContent(imageBytes, null, System.Threading.CancellationToken.None,
                out global::OfficeIMO.OfficeImageInfo info, ignoreTiffOrientation: true))
            throw new ArgumentException("The watermark image format is not recognized.", nameof(imageBytes));
        bool swapped = global::OfficeIMO.Drawing.OfficeImageMetadataInspector.Inspect(imageBytes, info.Format).Orientation
            >= global::OfficeIMO.Drawing.OfficeImageOrientation.Transpose;
        return swapped ? (info.Height, info.Width) : (info.Width, info.Height);
    }

    /// <summary>Creates an independent copy, including any encoded image bytes.</summary>
    public PdfWatermarkOptions Clone() {
        var copy = (PdfWatermarkOptions)MemberwiseClone();
        copy.ImageBytes = ImageBytes is null ? null : (byte[])ImageBytes.Clone();
        return copy;
    }

    internal void Validate() {
        if (!Guid.TryParseExact(Id, "N", out _))
            throw new ArgumentException("Watermark identifier must be a GUID in N format.", nameof(Id));
        Positive(Width, nameof(Width));
        Positive(Height, nameof(Height));
        Positive(FontSize, nameof(FontSize));
        Finite(Rotation, nameof(Rotation));
        _ = new PdfCanvasStampOptions { Opacity = Opacity };
        _ = new PdfCanvasTextBoxStyle { Font = Font };
        if (ImageBytes is null && string.IsNullOrWhiteSpace(Text))
            throw new ArgumentException("Watermark text is required.", nameof(Text));
        if (PageShare is { } share) {
            if (!(share > 0D && share <= 1D)) throw new ArgumentOutOfRangeException(nameof(PageShare), "The watermark's share of the page must be above 0 and at most 1.");
            if (X.HasValue || Y.HasValue) throw new ArgumentException("A watermark sized to the page is centered; X and Y must stay unset.", nameof(PageShare));
            if (ImageBytes is null && (Text.Contains('\r') || Text.Contains('\n'))) throw new ArgumentException("A watermark sized to the page needs words on one line.", nameof(Text));
        }
        if (ImageBytes is { Length: 0 }) throw new ArgumentException("Watermark image is empty.", nameof(ImageBytes));
    }

    internal void ValidateForComposition(string parameterName) {
        Validate();
        if (TargetPages is not null || X.HasValue || Y.HasValue || PageShare.HasValue || _renderingOptions is not null)
            throw new ArgumentException("A watermark for new pages is centered on every page of its slot; TargetPages, X, Y, PageShare and RenderingOptions apply only when stamping existing pages.", parameterName);
    }

    /// <summary>Stretches the text over a <see cref="Width"/> by <see cref="Height"/> box centered between the page margins.</summary>
    internal bool FitTextToBox { get; set; }

    /// <summary>Whether that box is centered between the edges of the page instead of its margins, across and down.</summary>
    internal (bool Across, bool Down) BoxOnPage { get; set; }

    /// <summary>Whether a picture is centered between the page margins instead of the edges of the page, across and down.</summary>
    internal (bool Across, bool Down) ImageBetweenMargins { get; set; }

    internal PdfTextWatermark? ToTextWatermark() => ImageBytes is not null ? null : new PdfTextWatermark(Text) {
        Font = Font,
        Bold = Font is PdfStandardFont.HelveticaBold or PdfStandardFont.HelveticaBoldOblique or PdfStandardFont.TimesBold
            or PdfStandardFont.TimesBoldItalic or PdfStandardFont.CourierBold or PdfStandardFont.CourierBoldOblique,
        Italic = Font is PdfStandardFont.HelveticaOblique or PdfStandardFont.HelveticaBoldOblique or PdfStandardFont.TimesItalic
            or PdfStandardFont.TimesBoldItalic or PdfStandardFont.CourierOblique or PdfStandardFont.CourierBoldOblique,
        FontSize = FitTextToBox ? Height : FontSize,
        BoxWidth = FitTextToBox ? Width.ToPoints() : null,
        BoxOnPage = BoxOnPage,
        Color = Color,
        Opacity = Opacity,
        RotationAngle = -Rotation
    };

    internal PdfImageWatermark? ToImageWatermark() => ImageBytes is { } image
        ? new PdfImageWatermark(image, Width, Height) { Opacity = Opacity, RotationAngle = -Rotation, CenteredBetweenMargins = ImageBetweenMargins }
        : null;

    private static void Positive(global::OfficeIMO.OfficeLength value, string name) {
        if (value <= global::OfficeIMO.OfficeLength.Zero) throw new ArgumentOutOfRangeException(name, "Watermark dimensions and font size must be positive.");
    }

    private static void Finite(double value, string name) {
        if (double.IsNaN(value) || double.IsInfinity(value))
            throw new ArgumentOutOfRangeException(name, "Watermark geometry must be finite.");
    }
}
