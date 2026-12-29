using AngleSharp.Html.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Word.Html;

internal partial class HtmlToWordConverter {
    internal const long MaximumDrawingExtent = 27_273_042_316_900L;

    internal async Task AddEditableLayoutRegionsAsync(
        WordDocument document,
        HtmlEditableLayoutProjection projection,
        HtmlWordExportOptions options,
        CancellationToken cancellationToken) {
        IReadOnlyList<IHtmlImageElement> allImages = projection.Regions
            .SelectMany(projection.GetSourceImages)
            .ToList()
            .AsReadOnly();
        await PrefetchRemoteImagesAsync(allImages, options, cancellationToken).ConfigureAwait(false);

        const double emusPerCssPixel = 9525D;
        int order = 0;
        foreach (HtmlRenderLayoutRegion region in projection.Regions.OrderBy(item => item.PaintOrder)) {
            cancellationToken.ThrowIfCancellationRequested();
            WordTextWrapping wrapping = region.RegionKind == HtmlRenderLayoutRegionKind.Floating
                ? WordTextWrapping.Square
                : region.ZIndex < 0 ? WordTextWrapping.BehindText : WordTextWrapping.InFrontOfText;
            WordTextBox textBox = document.AddTextBox(region.SourceText, new WordTextBoxOptions { Wrapping = wrapping });
            textBox.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            textBox.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
            int horizontalOffset = ToBoundedAnchorOffset(region.X, emusPerCssPixel, out bool horizontalSimplified);
            int verticalOffset = ToBoundedAnchorOffset(region.Y, emusPerCssPixel, out bool verticalSimplified);
            long nativeWidth = ToBoundedAnchorSize(region.Width, emusPerCssPixel, out bool widthSimplified);
            long nativeHeight = ToBoundedAnchorSize(region.Height, emusPerCssPixel, out bool heightSimplified);
            int containerWidthTwips = ToBoundedContainerWidth(region.Width, out bool containerWidthSimplified);
            textBox.HorizontalPositionOffset = OfficeLength.Emus(horizontalOffset);
            textBox.VerticalPositionOffset = OfficeLength.Emus(verticalOffset);
            textBox.Width = OfficeLength.Emus(nativeWidth);
            textBox.Height = OfficeLength.Emus(nativeHeight);
            textBox.AutoFit = WordTextBoxAutoFitType.NoAutoFit;
            textBox.RelativeWidthPercentage = 0;
            textBox.RelativeHeightPercentage = 0;
            long zOrder = 251659264L + region.ZIndex * 1024L + order++;
            zOrder = zOrder < 1L ? 1L : zOrder > uint.MaxValue ? uint.MaxValue : zOrder;
            textBox.ZOrder = checked((uint)zOrder);
            if (region.BackgroundColor.HasValue) textBox.FillColor = region.BackgroundColor.Value;
            if (horizontalSimplified || verticalSimplified || widthSimplified
                || heightSimplified || containerWidthSimplified) {
                options.ConversionReport.Add("OfficeIMO.Word.Html",
                    HtmlEditableLayoutDiagnosticCodes.PlacementSimplified,
                    "Word bounded an editable layout region's page anchor or size to its native range.",
                    OfficeDiagnosticSeverity.Warning, region.Source,
                    "x=" + region.X.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture)
                        + "; y=" + region.Y.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture)
                        + "; width=" + region.Width.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture)
                        + "; height=" + region.Height.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture)
                        + "; nativeRange=" + int.MinValue + ".." + int.MaxValue
                        + "; sizeRange=1.." + MaximumDrawingExtent,
                    OfficeConversionLossKind.Approximation);
            }

            WordParagraph paragraph = textBox.Paragraphs.First();
            IReadOnlyList<IHtmlImageElement> sourceImages = projection.GetSourceImages(region);
            IReadOnlyList<HtmlEditableLayoutPicture> renderedImages =
                HtmlEditableLayoutProjector.EnumeratePictures(region.Visuals, includeBackgroundImages: false)
                    .ToList()
                    .AsReadOnly();
            var projectedSources = new HashSet<IHtmlImageElement>();
            foreach (HtmlEditableLayoutPicture visual in renderedImages) {
                IHtmlImageElement? sourceImage = projection.GetSourceImage(visual.Source);
                if (sourceImage == null || !projectedSources.Add(sourceImage)) continue;
                AddEditableRegionImage(sourceImage, visual, document, options, paragraph, region,
                    containerWidthTwips);
            }
            foreach (IHtmlImageElement sourceImage in sourceImages) {
                if (projectedSources.Add(sourceImage)) {
                    AddEditableRegionImage(sourceImage, null, document, options, paragraph, region,
                        containerWidthTwips);
                }
            }

            if (region.BackgroundLayerCount > 0) {
                options.ConversionReport.Add("OfficeIMO.Word.Html",
                    HtmlEditableLayoutDiagnosticCodes.BackgroundLayersFlattened,
                    "Word retained the solid editable text-box background; extra CSS background image layers were omitted.",
                    OfficeDiagnosticSeverity.Warning, region.Source,
                    "backgroundLayers=" + region.BackgroundLayerCount,
                    OfficeConversionLossKind.Approximation);
            }
            if (region.BoxShadowLayerCount > 0) {
                options.ConversionReport.Add("OfficeIMO.Word.Html",
                    HtmlEditableLayoutDiagnosticCodes.EffectUnsupported,
                    "Word retained editable region geometry and content without unsupported CSS box-shadow layers.",
                    OfficeDiagnosticSeverity.Warning, region.Source,
                    "shadowLayers=" + region.BoxShadowLayerCount,
                    OfficeConversionLossKind.Approximation);
            }
        }
    }

    private static int ToCropPercentage(double fraction) =>
        checked((int)Math.Round(Math.Max(0D, Math.Min(1D, fraction)) * 100000D));

    private void AddEditableRegionImage(
        IHtmlImageElement sourceImage,
        HtmlEditableLayoutPicture? visual,
        WordDocument document,
        HtmlWordExportOptions options,
        WordParagraph paragraph,
        HtmlRenderLayoutRegion region,
        int containerWidthTwips) {
        ReportAccessibilityDiagnostics(sourceImage);
        paragraph = paragraph.ForNextImage();
        int before = paragraph.EnumerateImages().Count();
        ProcessImage(sourceImage, document, options, paragraph, headerFooter: null,
            resolveContainerWidthTwips: () => containerWidthTwips);
        IReadOnlyList<WordImage> paragraphImages = paragraph.EnumerateImages().ToList().AsReadOnly();
        if (paragraphImages.Count <= before) {
            AddRegionImageOmitted(options, region, sourceImage.Source,
                "The active Word image policy or resource limits rejected the picture.");
            return;
        }
        WordImage nativeImage = paragraphImages[paragraphImages.Count - 1];
        WordImage editableImage = nativeImage.Clone(paragraph);
        nativeImage.DrawingNode().Remove();
        nativeImage = editableImage;
        nativeImage.Transparency = null;
        nativeImage.CropLeftRatio = null;
        nativeImage.CropTopRatio = null;
        nativeImage.CropRightRatio = null;
        nativeImage.CropBottomRatio = null;
        if (!visual.HasValue) return;
        HtmlEditableLayoutPicture renderedPicture = visual.Value;
        nativeImage.Width = OfficeIMO.OfficeLength.Pixels(renderedPicture.Width);
        nativeImage.Height = OfficeIMO.OfficeLength.Pixels(renderedPicture.Height);
        if (renderedPicture.Opacity < 0.999D) {
            nativeImage.Transparency = (int)Math.Round((1D - renderedPicture.Opacity) * 100D);
        }
        if (renderedPicture.SourceCrop.HasCrop) {
            nativeImage.CropLeftRatio = ((double?)(ToCropPercentage(renderedPicture.SourceCrop.Left))) / 100000D;
            nativeImage.CropTopRatio = ((double?)(ToCropPercentage(renderedPicture.SourceCrop.Top))) / 100000D;
            nativeImage.CropRightRatio = ((double?)(ToCropPercentage(renderedPicture.SourceCrop.Right))) / 100000D;
            nativeImage.CropBottomRatio = ((double?)(ToCropPercentage(renderedPicture.SourceCrop.Bottom))) / 100000D;
        }
    }

    private static int ToBoundedAnchorOffset(double cssPixels, double unitsPerCssPixel, out bool simplified) {
        double value = Math.Round(cssPixels * unitsPerCssPixel);
        if (double.IsNaN(value)) {
            simplified = true;
            return 0;
        }
        if (value <= int.MinValue) {
            simplified = value < int.MinValue;
            return int.MinValue;
        }
        if (value >= int.MaxValue) {
            simplified = value > int.MaxValue;
            return int.MaxValue;
        }
        simplified = false;
        return (int)value;
    }

    internal static long ToBoundedAnchorSize(double cssPixels, double unitsPerCssPixel, out bool simplified) {
        double value = Math.Round(cssPixels * unitsPerCssPixel);
        if (double.IsNaN(value) || value <= 1D) {
            simplified = value != 1D;
            return 1L;
        }
        if (value >= MaximumDrawingExtent) {
            simplified = value > MaximumDrawingExtent;
            return MaximumDrawingExtent;
        }
        simplified = false;
        return (long)value;
    }

    private static int ToBoundedContainerWidth(double cssPixels, out bool simplified) {
        double value = Math.Round(cssPixels * 15D);
        if (double.IsNaN(value) || value <= 1D) {
            simplified = value != 1D;
            return 1;
        }
        if (value >= int.MaxValue) {
            simplified = value > int.MaxValue;
            return int.MaxValue;
        }
        simplified = false;
        return (int)value;
    }

    private static void AddRegionImageOmitted(
        HtmlWordExportOptions options,
        HtmlRenderLayoutRegion region,
        string? source,
        string detail) {
        options.ConversionReport.Add("OfficeIMO.Word.Html",
            HtmlEditableLayoutDiagnosticCodes.RegionImageOmitted,
            "A picture inside an editable Word layout region was omitted.",
            OfficeDiagnosticSeverity.Warning,
            string.IsNullOrWhiteSpace(source) ? region.Source : source,
            detail,
            OfficeConversionLossKind.Omission);
    }
}