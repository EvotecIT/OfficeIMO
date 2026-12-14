using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Controls placement of a source PDF page imported as a Form XObject onto target pages.</summary>
/// <remarks>The overlay rectangle uses physical points (1/72 inch) in the target page's rotated, crop-normalized frame, with a bottom-left origin after /UserUnit scaling.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfPageOverlayOptions : IPdfOperationCancellation {
    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    internal string? ContentIdentifier { get; set; }
    internal PdfWatermarkOptions? WatermarkSettings { get; set; }
    /// <summary>Optional clip in the normalized target-page frame, applied before the imported page is drawn.</summary>
    internal PdfPageRectangle? ClipRectangle { get; set; }
    private int _sourcePageNumber = 1;
    private double? _x;
    private double? _y;
    private double? _width;
    private double? _height;
    private double _opacity = 1D;
    private double _rotationDegrees;
    private OfficeBlendMode _blendMode = OfficeBlendMode.Normal;
    private OfficeAlignment _horizontalAlignment = OfficeAlignment.Center;
    private OfficeTextVerticalAlignment _verticalAlignment = OfficeTextVerticalAlignment.Center;
    private PdfPageOverlayFit _fit = PdfPageOverlayFit.Contain;

    /// <summary>One-based page number imported from the source PDF.</summary>
    public int SourcePageNumber {
        get => _sourcePageNumber;
        set {
            if (value < 1) throw new ArgumentOutOfRangeException(nameof(SourcePageNumber), value, "Source page number must be 1 or greater.");
            _sourcePageNumber = value;
        }
    }

    /// <summary>Optional target-page selector. Null applies the imported page to every target page.</summary>
    public OfficePageSelector? TargetPages { get; set; }
    /// <summary>How the imported page fits the target rectangle.</summary>
    public PdfPageOverlayFit Fit {
        get => _fit;
        set {
            if (value != PdfPageOverlayFit.None && value != PdfPageOverlayFit.Contain && value != PdfPageOverlayFit.Cover && value != PdfPageOverlayFit.Stretch) {
                throw new ArgumentOutOfRangeException(nameof(Fit), value, "Unsupported imported-page fit mode.");
            }
            _fit = value;
        }
    }
    /// <summary>Horizontal alignment inside the target page or target rectangle.</summary>
    public OfficeAlignment HorizontalAlignment {
        get => _horizontalAlignment;
        set {
            value = Guard.LeftCenterRightAlign(value, nameof(HorizontalAlignment), "Imported PDF page");
            _horizontalAlignment = value;
        }
    }
    /// <summary>Vertical alignment inside the target page or target rectangle.</summary>
    public OfficeTextVerticalAlignment VerticalAlignment {
        get => _verticalAlignment;
        set {
            if (value != OfficeTextVerticalAlignment.Top && value != OfficeTextVerticalAlignment.Center && value != OfficeTextVerticalAlignment.Bottom) throw new ArgumentOutOfRangeException(nameof(VerticalAlignment), value, "Unsupported imported-page vertical alignment.");
            _verticalAlignment = value;
        }
    }
    /// <summary>Optional target rectangle X coordinate in physical points in the normalized target-page frame.</summary>
    public double? X { get => _x; set { ValidateOptionalFinite(value, nameof(X)); _x = value; } }
    /// <summary>Optional target rectangle Y coordinate in physical points in the normalized target-page frame.</summary>
    public double? Y { get => _y; set { ValidateOptionalFinite(value, nameof(Y)); _y = value; } }
    /// <summary>Optional target rectangle width in physical points in the normalized target-page frame.</summary>
    public double? Width { get => _width; set { ValidateOptionalPositive(value, nameof(Width)); _width = value; } }
    /// <summary>Optional target rectangle height in physical points in the normalized target-page frame.</summary>
    public double? Height { get => _height; set { ValidateOptionalPositive(value, nameof(Height)); _height = value; } }
    /// <summary>Rotation in degrees around the target rectangle origin, in the normalized target-page frame.</summary>
    public double RotationDegrees {
        get => _rotationDegrees;
        set {
            if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(nameof(RotationDegrees), value, "Imported page rotation must be finite.");
            _rotationDegrees = value;
        }
    }
    /// <summary>Imported page opacity from 0 through 1.</summary>
    public double Opacity {
        get => _opacity;
        set {
            if (value < 0D || value > 1D || double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(nameof(Opacity), value, "Imported page opacity must be finite and between 0 and 1.");
            _opacity = value;
        }
    }
    /// <summary>Blend operation used when the imported page is composited over existing content.</summary>
    public OfficeBlendMode BlendMode {
        get => _blendMode;
        set {
            if (value < OfficeBlendMode.Normal || value > OfficeBlendMode.Luminosity) throw new ArgumentOutOfRangeException(nameof(BlendMode), value, "Unsupported imported-page blend mode.");
            _blendMode = value;
        }
    }
    /// <summary>Places the imported page before existing page content.</summary>
    public bool BehindContent { get; set; }

    /// <summary>Read options used for the imported source PDF, including its password and permission policy.</summary>
    public PdfLoadOptions? SourceReadOptions { get; set; }

    /// <summary>Sets the target pages from a rich page-selector expression.</summary>
    [PowerForge.Fluent.FluentMutator("TargetPages")]
    internal PdfPageOverlayOptions UseTargetPages(string selector) {
        TargetPages = OfficePageSelector.Parse(selector);
        return this;
    }

    internal PdfPageOverlayOptions Clone(bool? behindContent = null) => new PdfPageOverlayOptions {
        CancellationToken = CancellationToken,
        ContentIdentifier = ContentIdentifier,
        WatermarkSettings = WatermarkSettings?.Clone(),
        ClipRectangle = ClipRectangle,
        SourcePageNumber = SourcePageNumber,
        TargetPages = TargetPages,
        Fit = Fit,
        HorizontalAlignment = HorizontalAlignment,
        VerticalAlignment = VerticalAlignment,
        X = X,
        Y = Y,
        Width = Width,
        Height = Height,
        Opacity = Opacity,
        RotationDegrees = RotationDegrees,
        BlendMode = BlendMode,
        BehindContent = behindContent ?? BehindContent,
        SourceReadOptions = SourceReadOptions
    };

    private static void ValidateOptionalFinite(double? value, string paramName) {
        if (value.HasValue && (double.IsNaN(value.Value) || double.IsInfinity(value.Value))) throw new ArgumentOutOfRangeException(paramName, "Imported-page coordinates must be finite.");
    }

    private static void ValidateOptionalPositive(double? value, string paramName) {
        if (value.HasValue && (value.Value <= 0D || double.IsNaN(value.Value) || double.IsInfinity(value.Value))) throw new ArgumentOutOfRangeException(paramName, "Imported-page dimensions must be positive and finite.");
    }
}
