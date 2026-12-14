using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.ChartForgeX;
using static OfficeIMO.ChartForgeX.OfficeVisualPlacement;

namespace OfficeIMO.Word.ChartForgeX;

/// <summary>Places converted ChartForgeX artifacts in Word documents.</summary>
public static class WordVisualPlacementExtensions {
    /// <summary>Inserts a converted ChartForgeX artifact using its selected SVG or PNG payload in a Word paragraph.</summary>
    public static WordImage AddVisualArtifact(
        this WordParagraph paragraph,
        OfficeVisualConversionResult conversion,
        WordImageTextWrapping wrapping = WordImageTextWrapping.InLineWithText) {
        ArgumentNullException.ThrowIfNull(paragraph);
        ArgumentNullException.ThrowIfNull(conversion);
        using var stream = new MemoryStream(conversion.GetPlacementBytes(), writable: false);
        WordImage image = paragraph.AddImage(stream, ResolveFileName(conversion.Id, conversion.PlacementFileExtension), OfficeIMO.OfficeLength.Pixels(conversion.WidthPoints / PointsPerOfficePixel), OfficeIMO.OfficeLength.Pixels(conversion.HeightPoints / PointsPerOfficePixel), options: new OfficeIMO.Word.WordImageOptions { Wrapping = wrapping, AltText = conversion.AlternativeText });
        if (!conversion.IsDecorative) image.Title = ResolveTitle(conversion);
        return image;
    }

    /// <summary>Inserts a visual in Word, constraining its natural width to the paragraph's content area when no size is supplied.</summary>
    public static WordImage AddVisualArtifact(this WordParagraph paragraph, VisualArtifact artifact,
        OfficeVisualConversionOptions? options = null, WordImageTextWrapping wrapping = WordImageTextWrapping.InLineWithText) =>
        Place(artifact, options, conversion => {
            ArgumentNullException.ThrowIfNull(paragraph);
            if (options?.Width == null && options?.Height == null) {
                OfficeLength width = paragraph.GetContentWidth();
                if (conversion.Width > width) conversion = conversion.WithSize(width);
            }
            return paragraph.AddVisualArtifact(conversion, wrapping);
        });
}
