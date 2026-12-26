using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdgPage {
    /// <summary>Tests an already content-validated raster against the shared drawing/PDF format and transcode bounds.</summary>
    internal static bool IsWithinRasterProjectionProfile(OfficeImageInfo image) =>
        OfficeImagePdfCompatibility.IsSupportedFormat(image.Format) &&
        (image.Format is OfficeImageFormat.Png or OfficeImageFormat.Jpeg ||
            OfficeImagePdfCompatibility.TryValidateTranscodeDimensions(image,
                OfficeImagePdfCompatibility.DefaultMaxTranscodePixels, out _));

    private static bool TryReadProjectedImage(byte[]? bytes, CancellationToken token, out OfficeImageInfo image, out int svgLosses, out string? omitted) {
        image = null!; svgLosses = 0; omitted = null;
        if (bytes == null || !OfficeImageReader.TryValidateContent(bytes, null, out image, token)) return false;
        if (image.Format is OfficeImageFormat.Emf or OfficeImageFormat.Wmf) return IsDrawableMetafile(bytes, out omitted, token);
        return image.Format == OfficeImageFormat.Svg
            ? OfficeSvgDrawingReader.TryRead(bytes, new OfficeSvgDrawingReaderOptions { CancellationToken = token }, out _, out svgLosses)
            : IsWithinRasterProjectionProfile(image);
    }

    /// <summary>Whether a metafile draws something. A registered codec may draw all of it, so then the renderer reports what is missing.</summary>
    private static bool IsDrawableMetafile(byte[] bytes, out string? omitted, CancellationToken token) {
        bool drawable = OfficeMetafileSvgConverter.TryConvert(bytes, out _, out omitted, token);
        if (OfficeRasterImageCodecs.Resolve(null) != null) omitted = null;
        return drawable;
    }

    private static OfficeImageProjection? ProjectImageCrop(OdgShape shape, OfficeImageInfo image, double width, double height, OdfConversionReport report) {
        string feature = "shape:" + shape.Name + ":image-crop";
        try {
            OfficeInsets? crop = shape.Crop;
            OfficeImageProjection? projection = OdfImageCropCodec.Project(crop, image, width, height);
            if (crop.HasValue) report.Add(feature, OdfConversionMappingStatus.Converted,
                message: projection.HasValue ? "Intrinsic crop offsets retain source pixels and empty margins while scaling into the frame." : "The crop window has no intersection with image pixels; the frame remains empty.");
            return projection;
        } catch (Exception exception) when (exception is FormatException || exception is ArgumentException || exception is InvalidDataException || exception is NotSupportedException || exception is OverflowException) {
            report.Add(feature, OdfConversionMappingStatus.Unsupported, message: exception.Message + " The image uses an uncropped projection fallback.");
            return new OfficeImageProjection(new OfficeImagePlacement(0, 0, width, height));
        }
    }

    private static OfficeImageProjection? ProjectImageMirror(OdgShape shape, int pageNumber, OfficeImageProjection? projection, double width, double height, OdfConversionReport report) {
        string feature = "shape:" + shape.Name + ":image-mirror";
        try {
            OdfImageMirror? mirror = shape.Mirror;
            if (!mirror.HasValue || mirror == OdfImageMirror.None) return projection;
            const OdfImageMirror conditional = OdfImageMirror.HorizontalOnOddPages | OdfImageMirror.HorizontalOnEvenPages;
            if (pageNumber <= 0 && (mirror.Value & conditional) != 0)
                throw new NotSupportedException("Page-dependent mirroring requires a page in the drawing.");
            var parity = pageNumber % 2 == 0 ? OdfImageMirror.HorizontalOnEvenPages : OdfImageMirror.HorizontalOnOddPages;
            bool horizontal = (mirror.Value & (OdfImageMirror.Horizontal | parity)) != 0;
            bool vertical = (mirror.Value & OdfImageMirror.Vertical) != 0;
            report.Add(feature, OdfConversionMappingStatus.Converted,
                message: "Image mirroring uses the current page and reflects cropped pixels and margins around the frame center.");
            if (!horizontal && !vertical) return projection;
            if (!projection.HasValue) return null;
            OfficeImageProjection crop = projection.Value;
            return new OfficeImageProjection(crop.Placement, crop.SourceCrop, rotationCenterX: width / 2D, rotationCenterY: height / 2D, flipHorizontal: horizontal, flipVertical: vertical);
        } catch (Exception exception) when (exception is InvalidDataException || exception is NotSupportedException) {
            report.Add(feature, OdfConversionMappingStatus.Unsupported, message: exception.Message + " The image uses an unmirrored projection fallback.");
            return projection;
        }
    }
}
