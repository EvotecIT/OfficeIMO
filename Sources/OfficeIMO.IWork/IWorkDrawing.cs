using OfficeIMO.Drawing;

namespace OfficeIMO.IWork;

/// <summary>Page dimensions and margins recovered from a Pages document.</summary>
public sealed class IWorkPageLayout {
    internal IWorkPageLayout(double widthPoints, double heightPoints, double leftMarginPoints,
        double rightMarginPoints, double topMarginPoints, double bottomMarginPoints,
        double headerMarginPoints, double footerMarginPoints, bool isLandscape) {
        WidthPoints = widthPoints;
        HeightPoints = heightPoints;
        LeftMarginPoints = leftMarginPoints;
        RightMarginPoints = rightMarginPoints;
        TopMarginPoints = topMarginPoints;
        BottomMarginPoints = bottomMarginPoints;
        HeaderMarginPoints = headerMarginPoints;
        FooterMarginPoints = footerMarginPoints;
        IsLandscape = isLandscape;
    }

    internal double WidthPoints { get; }
    /// <summary>Gets page width.</summary>
    public OfficeLength Width => IWorkUnits.FromPoints(WidthPoints);
    internal double HeightPoints { get; }
    /// <summary>Gets page height.</summary>
    public OfficeLength Height => IWorkUnits.FromPoints(HeightPoints);
    internal double LeftMarginPoints { get; }
    /// <summary>Gets left margin.</summary>
    public OfficeLength LeftMargin => IWorkUnits.FromPoints(LeftMarginPoints);
    internal double RightMarginPoints { get; }
    /// <summary>Gets right margin.</summary>
    public OfficeLength RightMargin => IWorkUnits.FromPoints(RightMarginPoints);
    internal double TopMarginPoints { get; }
    /// <summary>Gets top margin.</summary>
    public OfficeLength TopMargin => IWorkUnits.FromPoints(TopMarginPoints);
    internal double BottomMarginPoints { get; }
    /// <summary>Gets bottom margin.</summary>
    public OfficeLength BottomMargin => IWorkUnits.FromPoints(BottomMarginPoints);
    internal double HeaderMarginPoints { get; }
    /// <summary>Gets header distance.</summary>
    public OfficeLength HeaderMargin => IWorkUnits.FromPoints(HeaderMarginPoints);
    internal double FooterMarginPoints { get; }
    /// <summary>Gets footer distance.</summary>
    public OfficeLength FooterMargin => IWorkUnits.FromPoints(FooterMarginPoints);
    /// <summary>Gets whether the source declares landscape orientation.</summary>
    public bool IsLandscape { get; }
}

/// <summary>Position and size recovered from an iWork drawable.</summary>
public sealed class IWorkGeometry {
    internal IWorkGeometry(double leftPoints, double topPoints, double widthPoints,
        double heightPoints, double rotationDegrees) {
        LeftPoints = leftPoints;
        TopPoints = topPoints;
        WidthPoints = widthPoints;
        HeightPoints = heightPoints;
        RotationDegrees = rotationDegrees;
    }

    internal double LeftPoints { get; }
    /// <summary>Gets the horizontal position.</summary>
    public OfficeLength Left => IWorkUnits.FromPoints(LeftPoints);
    internal double TopPoints { get; }
    /// <summary>Gets the vertical position.</summary>
    public OfficeLength Top => IWorkUnits.FromPoints(TopPoints);
    internal double WidthPoints { get; }
    /// <summary>Gets the width.</summary>
    public OfficeLength Width => IWorkUnits.FromPoints(WidthPoints);
    internal double HeightPoints { get; }
    /// <summary>Gets the height.</summary>
    public OfficeLength Height => IWorkUnits.FromPoints(HeightPoints);
    /// <summary>Gets clockwise rotation in degrees.</summary>
    public double RotationDegrees { get; }
}

/// <summary>Two-dimensional canvas size recovered from an iWork document.</summary>
public sealed class IWorkCanvasSize {
    internal IWorkCanvasSize(double widthPoints, double heightPoints) {
        WidthPoints = widthPoints;
        HeightPoints = heightPoints;
    }
    internal double WidthPoints { get; }
    /// <summary>Gets width.</summary>
    public OfficeLength Width => IWorkUnits.FromPoints(WidthPoints);
    internal double HeightPoints { get; }
    /// <summary>Gets height.</summary>
    public OfficeLength Height => IWorkUnits.FromPoints(HeightPoints);
}

/// <summary>An embedded image recovered from an iWork data reference.</summary>
public sealed class IWorkImageAsset {
    private readonly byte[] _bytes;

    internal IWorkImageAsset(string fileName, string packagePath, string mediaType,
        byte[] bytes, int? pixelWidth, int? pixelHeight, IWorkGeometry? geometry,
        bool hasMask, string? hyperlink, string? accessibilityDescription, IWorkObjectIdentity? sourceIdentity = null,
        OfficeImageSourceCrop sourceCrop = default) {
        FileName = fileName;
        PackagePath = packagePath;
        MediaType = mediaType;
        _bytes = bytes;
        PixelWidth = pixelWidth;
        PixelHeight = pixelHeight;
        Geometry = geometry;
        HasMask = hasMask;
        SourceCrop = sourceCrop;
        Hyperlink = hyperlink;
        AccessibilityDescription = accessibilityDescription;
        SourceIdentity = sourceIdentity;
    }

    /// <summary>Gets the source-preferred file name.</summary>
    public string FileName { get; }
    /// <summary>Gets the normalized package entry path.</summary>
    public string PackagePath { get; }
    /// <summary>Gets the native image drawable identity.</summary>
    public IWorkObjectIdentity? SourceIdentity { get; }
    /// <summary>Gets the detected media type.</summary>
    public string MediaType { get; }
    /// <summary>Gets the embedded byte count.</summary>
    public long Length => _bytes.LongLength;
    /// <summary>Gets validated raster width, when available.</summary>
    public int? PixelWidth { get; }
    /// <summary>Gets validated raster height, when available.</summary>
    public int? PixelHeight { get; }
    /// <summary>Gets the visible source frame, including a supported rectangular mask.</summary>
    public IWorkGeometry? Geometry { get; }
    /// <summary>Gets whether the source image has a mask/crop object.</summary>
    public bool HasMask { get; }
    internal OfficeImageSourceCrop SourceCrop { get; }
    /// <summary>Gets a drawable hyperlink target.</summary>
    public string? Hyperlink { get; }
    /// <summary>Gets source accessibility description text.</summary>
    public string? AccessibilityDescription { get; }
    /// <summary>Returns a defensive copy of the embedded bytes.</summary>
    public byte[] GetBytes() => _bytes.ToArray();
}

/// <summary>The native anchor of a Keynote text box whose height depends on text layout.</summary>
public sealed class IWorkTextBoxAutoHeightAnchor {
    internal IWorkTextBoxAutoHeightAnchor(double leftPoints, double centerYPoints, double widthPoints) {
        LeftPoints = leftPoints;
        CenterYPoints = centerYPoints;
        WidthPoints = widthPoints;
    }

    internal double LeftPoints { get; }
    /// <summary>Gets the horizontal position.</summary>
    public OfficeLength Left => IWorkUnits.FromPoints(LeftPoints);
    internal double CenterYPoints { get; }
    /// <summary>Gets the vertical center of the text box.</summary>
    public OfficeLength CenterY => IWorkUnits.FromPoints(CenterYPoints);
    internal double WidthPoints { get; }
    /// <summary>Gets the fixed width.</summary>
    public OfficeLength Width => IWorkUnits.FromPoints(WidthPoints);
}

/// <summary>A positioned rich-text box recovered from an iWork canvas.</summary>
public sealed class IWorkTextBox {
    internal IWorkTextBox(IWorkTextContent content, IWorkGeometry? geometry,
        string? hyperlink, string? accessibilityDescription, IWorkObjectIdentity? sourceIdentity = null,
        IWorkTextBoxLayout? layout = null, IWorkTextBoxAutoHeightAnchor? autoHeightAnchor = null) {
        Content = content;
        Geometry = geometry;
        Hyperlink = hyperlink;
        AccessibilityDescription = accessibilityDescription;
        SourceIdentity = sourceIdentity;
        Layout = layout;
        AutoHeightAnchor = autoHeightAnchor;
    }

    /// <summary>Gets the rich text content.</summary>
    public IWorkTextContent Content { get; }
    /// <summary>Gets selected native text-frame formatting, or null when unspecified.</summary>
    public IWorkTextBoxLayout? Layout { get; }
    /// <summary>Gets the native text-shape identity, separately from its content storage.</summary>
    public IWorkObjectIdentity? SourceIdentity { get; }
    /// <summary>Gets source drawable geometry.</summary>
    public IWorkGeometry? Geometry { get; }
    /// <summary>Gets the native anchor when the box has a fixed width and no stored height.</summary>
    public IWorkTextBoxAutoHeightAnchor? AutoHeightAnchor { get; }
    /// <summary>Gets a drawable hyperlink target.</summary>
    public string? Hyperlink { get; }
    /// <summary>Gets source accessibility description text.</summary>
    public string? AccessibilityDescription { get; }
}
