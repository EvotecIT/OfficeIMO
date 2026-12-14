using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.ChartForgeX;
using OfficeIMO.Drawing;
using static OfficeIMO.ChartForgeX.OfficeVisualPlacement;

namespace OfficeIMO.PowerPoint.ChartForgeX;

/// <summary>Places converted ChartForgeX artifacts on PowerPoint slides.</summary>
public static class PowerPointVisualPlacementExtensions {
    /// <summary>Inserts a converted ChartForgeX artifact using its selected SVG or PNG payload on a PowerPoint slide.</summary>
    public static PowerPointImage AddVisualArtifact(
        this PowerPointSlide slide,
        OfficeVisualConversionResult conversion,
        OfficeLength left = default,
        OfficeLength top = default) {
        ArgumentNullException.ThrowIfNull(slide);
        ArgumentNullException.ThrowIfNull(conversion);
        using var stream = new MemoryStream(conversion.GetPlacementBytes(), writable: false);
        PowerPointImage picture = slide.AddImage(
            stream,
            conversion.PlacementFormat == OfficeVisualMediaFormat.Svg ? OfficeImageFormat.Svg : OfficeImageFormat.Png,
            left,
            top,
            conversion.Width,
            conversion.Height);
        if (conversion.IsDecorative) {
            picture.Decorative = true;
        } else {
            picture.Title = ResolveTitle(conversion);
            picture.AltText = conversion.AlternativeText;
        }
        return picture;
    }

    /// <summary>Inserts a visual at a slide position.</summary>
    /// <remarks>Use a layout box to constrain both dimensions.</remarks>
    public static PowerPointImage AddVisualArtifact(this PowerPointSlide slide, VisualArtifact artifact,
        OfficeLength left = default, OfficeLength top = default, OfficeVisualConversionOptions? options = null) =>
        Place(artifact, options, conversion => slide.AddVisualArtifact(conversion, left, top));

    /// <summary>Inserts a visual proportionally inside a slide layout box.</summary>
    public static PowerPointImage AddVisualArtifact(this PowerPointSlide slide, VisualArtifact artifact,
        PowerPointLayoutBox box, OfficeVisualConversionOptions? options = null) =>
        Place(artifact, options, conversion => slide.AddVisualArtifact(conversion, box, options?.Fit ?? OfficeImageFit.Contain));

    /// <summary>Places a reusable conversion inside a slide layout box without rendering it again.</summary>
    public static PowerPointImage AddVisualArtifact(this PowerPointSlide slide, OfficeVisualConversionResult conversion,
        PowerPointLayoutBox box, OfficeImageFit fit = OfficeImageFit.Contain) {
        ArgumentNullException.ThrowIfNull(slide);
        ArgumentNullException.ThrowIfNull(conversion);
        var fitted = conversion.WithSize(box.Width, box.Height, fit);
        return slide.AddVisualArtifact(fitted, box.Left + (box.Width - fitted.Width) * 0.5D,
            box.Top + (box.Height - fitted.Height) * 0.5D);
    }
}
