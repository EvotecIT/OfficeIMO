using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Visible signature widget and dependency-free appearance-stream settings.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfVisibleSignatureAppearanceOptions {
    private int _pageNumber = 1;
    private double _width = 180;
    private double _height = 48;
    private double _fontSize = 10;
    private double _imagePadding = 4;
    private byte[]? _imageBytes;
    private long _maximumEncodedImageBytes = PdfImageInput.DefaultMaximumEncodedBytes;

    /// <summary>One-based page number that receives the signature widget.</summary>
    public int PageNumber {
        get => _pageNumber;
        set => _pageNumber = value > 0 ? value : throw new ArgumentOutOfRangeException(nameof(value), "Page number must be positive.");
    }

    /// <summary>Left edge in page user-space units.</summary>
    public double X { get; set; } = 36;

    /// <summary>Bottom edge in page user-space units.</summary>
    public double Y { get; set; } = 36;

    /// <summary>Widget width in page user-space units.</summary>
    public double Width {
        get => _width;
        set => _width = ValidatePositive(value, nameof(value));
    }

    /// <summary>Widget height in page user-space units.</summary>
    public double Height {
        get => _height;
        set => _height = ValidatePositive(value, nameof(value));
    }

    /// <summary>
    /// Appearance text, with a line break between lines. Defaults to the signature field name when omitted. Lines that are
    /// too wide wrap, and text that is still too tall gets smaller, down to 40% of <see cref="FontSize"/>.
    /// The box cuts off text that is too long even then.
    /// </summary>
    public string? Text { get; set; }

    /// <summary>Whether the appearance text is drawn. Defaults to true for compatibility.</summary>
    public bool ShowText { get; set; } = true;

    /// <summary>Embedded TrueType font required when ShowText is true. Text appearances never use an unembedded fallback font.</summary>
    public PdfEmbeddedFont? Font { get; set; }

    /// <summary>Largest appearance font size in page user-space units.</summary>
    public double FontSize {
        get => _fontSize;
        set => _fontSize = ValidatePositive(value, nameof(value));
    }

    /// <summary>Appearance background color.</summary>
    public global::OfficeIMO.OfficeColor BackgroundColor { get; set; } = global::OfficeIMO.OfficeColor.White;

    /// <summary>Whether the background rectangle is filled. Defaults to true for compatibility.</summary>
    public bool ShowBackground { get; set; } = true;

    /// <summary>Appearance border color.</summary>
    public global::OfficeIMO.OfficeColor BorderColor { get; set; } = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D);

    /// <summary>Whether the border rectangle is stroked. Defaults to true for compatibility.</summary>
    public bool ShowBorder { get; set; } = true;

    /// <summary>Appearance text color.</summary>
    public global::OfficeIMO.OfficeColor TextColor { get; set; } = global::OfficeIMO.OfficeColor.Black;

    /// <summary>
    /// Optional raster image drawn behind the appearance text, or beside it with <see cref="TextBesideImage"/>. The supplied bytes are defensively copied
    /// and accept the same managed raster formats as <see cref="PdfDocument.TryValidateImageBytes"/>.
    /// </summary>
    public byte[]? ImageBytes {
        get => _imageBytes is null ? null : (byte[])_imageBytes.Clone();
        set {
            if (value is not null) PdfImageInput.EnsureWithinLimit(value.LongLength, MaxEncodedImageBytes);
            _imageBytes = value is null ? null : (byte[])value.Clone();
        }
    }

    /// <summary>Whether text goes to the right of the image instead of over it. Off by default.</summary>
    public bool TextBesideImage { get; set; }

    /// <summary>Maximum encoded appearance image bytes, 128 MiB by default.</summary>
    public long MaxEncodedImageBytes {
        get => _maximumEncodedImageBytes;
        set {
            PdfImageInput.ValidateMaximum(value);
            if (_imageBytes is not null) PdfImageInput.EnsureWithinLimit(_imageBytes.LongLength, value);
            _maximumEncodedImageBytes = value;
        }
    }

    /// <summary>How the image is fitted into the padded signature rectangle.</summary>
    public OfficeImageFit ImageFit { get; set; } = OfficeImageFit.Contain;

    /// <summary>Padding between the image and the signature rectangle edges, in page user-space units.</summary>
    public double ImagePadding {
        get => _imagePadding;
        set => _imagePadding = ValidateNonNegative(value, nameof(value));
    }

    internal byte[]? GetImageBytes() {
        if (_imageBytes is null) return null;
        PdfImageInput.EnsureWithinLimit(_imageBytes.LongLength, MaxEncodedImageBytes);
        return (byte[])_imageBytes.Clone();
    }

    private static double ValidatePositive(double value, string parameterName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0) {
            throw new ArgumentOutOfRangeException(parameterName, "Value must be finite and positive.");
        }

        return value;
    }

    private static double ValidateNonNegative(double value, string parameterName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0) {
            throw new ArgumentOutOfRangeException(parameterName, "Value must be finite and non-negative.");
        }

        return value;
    }
}
