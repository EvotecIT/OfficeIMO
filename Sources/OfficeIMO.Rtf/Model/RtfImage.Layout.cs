namespace OfficeIMO.Rtf;

[PowerForge.Fluent.Fluent]
public sealed partial class RtfImage {
    /// <summary>Resolves the picture's unscaled and visible sizes. Pixel sizes use 96 DPI when no goal size is supplied.</summary>
    /// <param name="fallbackWidth">The width to use when the picture declares neither a goal size nor a pixel size.</param>
    /// <param name="fallbackHeight">The height to use when the picture declares neither a goal size nor a pixel size.</param>
    public RtfImageLayout ResolveLayout(OfficeLength? fallbackWidth = null, OfficeLength? fallbackHeight = null) =>
        ResolveLayoutTwips(fallbackWidth?.ToEmus() / 635d, fallbackHeight?.ToEmus() / 635d);

    // Converters work in twips, the unit of the picture controls.
    internal RtfImageLayout ResolveLayoutTwips(double? fallbackWidthTwips = null, double? fallbackHeightTwips = null) {
        // A metafile states its source size in hundredths of a millimeter, every other picture in pixels.
        double sourceUnit = Format is OfficeImageFormat.Wmf or OfficeImageFormat.Emf ? 1440d / 2540d : 15d;
        double? width = DesiredWidthTwips ?? (SourceWidth.HasValue ? SourceWidth.Value * sourceUnit : fallbackWidthTwips);
        double? height = DesiredHeightTwips ?? (SourceHeight.HasValue ? SourceHeight.Value * sourceUnit : fallbackHeightTwips);
        double scaleX = (ScaleXPercent ?? 100) / 100d;
        double scaleY = (ScaleYPercent ?? 100) / 100d;
        double? visibleWidth = (width - (double)(CropLeftTwips ?? 0) - (CropRightTwips ?? 0)) * scaleX;
        double? visibleHeight = (height - (double)(CropTopTwips ?? 0) - (CropBottomTwips ?? 0)) * scaleY;
        if (scaleX <= 0 || scaleY <= 0 || width <= 0 || height <= 0 || visibleWidth <= 0 || visibleHeight <= 0) {
            throw new InvalidDataException("Picture scaling and cropping must leave a positive visible size.");
        }
        return new RtfImageLayout(width, height, visibleWidth, visibleHeight, scaleX, scaleY);
    }
}

/// <summary>Resolved picture dimensions, before and after cropping and scaling.</summary>
public sealed class RtfImageLayout {
    internal RtfImageLayout(double? width, double? height, double? visibleWidth, double? visibleHeight, double scaleX, double scaleY) {
        WidthTwips = width; HeightTwips = height; VisibleWidthTwips = visibleWidth; VisibleHeightTwips = visibleHeight; ScaleX = scaleX; ScaleY = scaleY;
    }

    /// <summary>Width before cropping and scaling.</summary>
    public OfficeLength? Width => FromTwips(WidthTwips);

    /// <summary>Height before cropping and scaling.</summary>
    public OfficeLength? Height => FromTwips(HeightTwips);

    /// <summary>Visible width after cropping and scaling.</summary>
    public OfficeLength? VisibleWidth => FromTwips(VisibleWidthTwips);

    /// <summary>Visible height after cropping and scaling.</summary>
    public OfficeLength? VisibleHeight => FromTwips(VisibleHeightTwips);

    /// <summary>Horizontal scale multiplier.</summary>
    public double ScaleX { get; }

    /// <summary>Vertical scale multiplier.</summary>
    public double ScaleY { get; }

    // Scaling can leave fractions of a twip, which converters keep until they place the picture.
    internal double? WidthTwips { get; }

    internal double? HeightTwips { get; }

    internal double? VisibleWidthTwips { get; }

    internal double? VisibleHeightTwips { get; }

    private static OfficeLength? FromTwips(double? twips) =>
        twips.HasValue ? OfficeLength.Emus(checked((long)Math.Round(twips.Value * 635d, MidpointRounding.AwayFromZero))) : null;
}
