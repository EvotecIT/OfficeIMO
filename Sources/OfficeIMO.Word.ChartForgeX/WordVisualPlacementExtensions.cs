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
        WordTextWrapping wrapping = WordTextWrapping.InLineWithText) {
        ArgumentNullException.ThrowIfNull(paragraph);
        ArgumentNullException.ThrowIfNull(conversion);
        using var stream = new MemoryStream(conversion.PlacementBytes, writable: false);
        WordImage image = paragraph.AddImage(stream, OfficeLength.Pixels(conversion.WidthPoints / PointsPerOfficePixel), OfficeLength.Pixels(conversion.HeightPoints / PointsPerOfficePixel), new WordImageOptions { FileName = ResolveFileName(conversion.Id, conversion.PlacementFileExtension), Wrapping = wrapping, AltText = conversion.AltText });
        if (conversion.Decorative) image.Decorative = true;
        else image.AltTextTitle = conversion.AltTextTitle;
        return image;
    }

    /// <summary>Inserts a visual in Word, constraining its natural width to the paragraph's content area when no size is supplied.</summary>
    public static WordImage AddVisualArtifact(this WordParagraph paragraph, VisualArtifact artifact,
        WordTextWrapping wrapping = WordTextWrapping.InLineWithText, OfficeVisualConversionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(paragraph);
        return Place(artifact, options, conversion => {
            if (options?.Width == null && options?.Height == null) {
                OfficeLength width = paragraph.GetContentWidth();
                if (conversion.Width > width) conversion = conversion.WithSize(width);
            }
            return paragraph.AddVisualArtifact(conversion, wrapping);
        });
    }

    /// <summary>Inserts a converted ChartForgeX artifact in a new paragraph at the end of the document.</summary>
    public static WordImage AddVisualArtifact(
        this WordDocument document,
        OfficeVisualConversionResult conversion,
        WordTextWrapping wrapping = WordTextWrapping.InLineWithText) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(conversion);
        return document.AddParagraph().AddVisualArtifact(conversion, wrapping);
    }

    /// <summary>Inserts a visual in a new paragraph at the end of the document, constraining its natural width to the page's content area when no size is supplied.</summary>
    /// <remarks>The visual is converted before the paragraph is added, so a refused conversion leaves the document unchanged.</remarks>
    public static WordImage AddVisualArtifact(this WordDocument document, VisualArtifact artifact,
        WordTextWrapping wrapping = WordTextWrapping.InLineWithText, OfficeVisualConversionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        return Place(artifact, options, conversion => {
            WordParagraph paragraph = document.AddParagraph();
            if (options?.Width == null && options?.Height == null) {
                OfficeLength width = paragraph.GetContentWidth();
                if (conversion.Width > width) conversion = conversion.WithSize(width);
            }
            return paragraph.AddVisualArtifact(conversion, wrapping);
        });
    }
}
