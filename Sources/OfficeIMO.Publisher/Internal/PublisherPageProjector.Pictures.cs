using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;

namespace OfficeIMO.Publisher.Internal;

internal sealed partial class PublisherPageProjector {
    private OfficeArtPictureEffectProjector PictureEffects(OfficeArtPictureProperties picture, uint objectId) {
        OfficeArtPictureEffectProjector effects = OfficeArtPictureEffectProjector.Create(picture,
            reference => reference.TryResolve(index => index < NativeContents.Palette.Count ? NativeContents.Palette[index] : null,
                out OfficeColor color) ? color : null);
        string location = PublisherEscherReader.ShapeLocation(objectId);
        if ((effects.Limits & (OfficeArtPictureEffectLimit.InvalidBrightness | OfficeArtPictureEffectLimit.InvalidContrast)) != 0)
            _context.Add("PUB_PICTURE_TONE_INVALID", "An invalid native brightness or contrast control was omitted; other valid picture controls remain applicable.",
                OfficeConversionLossKind.Omission, location);
        if ((effects.Limits & OfficeArtPictureEffectLimit.UnresolvedTransparentColor) != 0)
            _context.Add("PUB_PICTURE_TRANSPARENT_COLOR_UNRESOLVED", "The native transparent-color key could not be resolved and was omitted.",
                OfficeConversionLossKind.Omission, location);
        if ((effects.Limits & (OfficeArtPictureEffectLimit.UnqualifiedRecolor | OfficeArtPictureEffectLimit.ExtendedColor)) != 0)
            _context.Add("PUB_PICTURE_RECOLOR_UNASSESSED", "Native recoloring and extended color modifications require additional qualified projection.",
                OfficeConversionLossKind.Unassessed, location);
        return effects;
    }

    private readonly Dictionary<int, ProjectedMetafile> _metafiles = new();
    private sealed record ProjectedMetafile(byte[] Png, IReadOnlyList<OfficeDiagnostic> Diagnostics);

    private byte[] ProjectImage(PublisherImage image, uint objectId, OfficeArtPictureEffectProjector effects, out string contentType) {
        contentType = image.ContentType;
        OfficeImageFormat format = OfficeImageInfo.FromContentType(contentType);
        bool metafile = format is OfficeImageFormat.Wmf or OfficeImageFormat.Emf;
        // A metafile stays a vector picture unless picture controls or the application codec have to paint it.
        if (!effects.HasProjection) {
            if (!metafile) return image.Bytes;
            if (OfficeMetafileSvgConverter.TryConvertPreferred(image.Bytes, _context.Options.ImageCodec, out _, out string? omitted, _context.Token)) {
                if (omitted != null)
                    _context.Add(OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss, OfficeMetafileSvgConverter.DescribeOmission(omitted),
                        OfficeConversionLossKind.Omission, PublisherEscherReader.ShapeLocation(objectId));
                return image.Bytes;
            }
        }
        // Every use of a metafile without picture controls paints the same raster, so the codec runs once per image.
        if (!effects.HasProjection && _metafiles.TryGetValue(image.Id, out ProjectedMetafile? decoded)) {
            foreach (OfficeDiagnostic diagnostic in decoded.Diagnostics)
                _context.Add(diagnostic.Code, diagnostic.Message, diagnostic.LossKind, PublisherEscherReader.ShapeLocation(objectId));
            contentType = "image/png";
            return decoded.Png;
        }
        _context.AccountImageProcessing(image.Bytes.Length);
        long maximumPixels = _context.Options.MaxRasterPixels;
        PixelLimit pixelLimit = new(nameof(PublisherLoadOptions.MaxRasterPixels), _context.Options.MaxRasterPixels);
        if (effects.HasProjection && _context.RemainingImageProcessingPixels / 2 < maximumPixels) {
            maximumPixels = _context.RemainingImageProcessingPixels / 2;
            pixelLimit = ProcessingPixelLimit;
            if (maximumPixels < 1) throw ProcessingPixelLimit.Exception("Publisher image processing pixel limit exceeded.");
        }
        List<OfficeDiagnostic> decodeDiagnostics = new();
        OfficeRasterImage raster = metafile ? DecodeMetafile(image, objectId, maximumPixels, pixelLimit, decodeDiagnostics)
            : DecodeEffectRaster(image, objectId, maximumPixels, pixelLimit);
        if (effects.HasProjection) {
            _context.AccountImageProcessingPixels(checked((long)raster.Width * raster.Height * 2));
            raster = effects.Apply(raster, _context.Token);
            _context.Add("PUB_PICTURE_EFFECT_APPROXIMATED",
                "Native picture controls use an exact source-RGB transparency key, encoded-RGB tone adjustment and BT.709 grayscale or a 50-percent two-color threshold. Native color space, effect ordering and Publisher-rendered pixels are not qualified.",
                OfficeConversionLossKind.Approximation, PublisherEscherReader.ShapeLocation(objectId));
        }
        contentType = "image/png";
        byte[] png = OfficeRasterImageEncoder.Encode(raster, OfficeImageExportFormat.Png, null, _context.Options.MaxImageBytes, _context.Token);
        if (!effects.HasProjection) _metafiles.Add(image.Id, new ProjectedMetafile(png, decodeDiagnostics));
        return png;
    }

    /// <summary>The configured option behind a pixel bound, so a raster over it is reported as that limit, not as damage.</summary>
    private readonly struct PixelLimit {
        internal PixelLimit(string name, long value) { Name = name; Value = value; }
        internal string Name { get; }
        internal long Value { get; }
        internal OfficeLimitExceededException Exception(string message) =>
            new(OfficeLimitOwners.Publisher, Name, Value, message: message);
    }

    private PixelLimit ProcessingPixelLimit =>
        new(nameof(PublisherLoadOptions.MaxImageProcessingPixels), _context.Options.MaxImageProcessingPixels);

    private OfficeRasterImage DecodeEffectRaster(PublisherImage image, uint objectId, long maximumPixels, PixelLimit pixelLimit) {
        long inspectionPixels = Math.Min(_context.RemainingImageProcessingPixels, 50_000_000);
        if (OfficeImageReader.TryIdentifyByContent(image.Bytes, null, _context.Token, out OfficeImageInfo identified) &&
            OfficeRasterDecodeInfo.CountsFrameInspectionPixels(identified.Format)) {
            inspectionPixels = Math.Min(50_000_000,
                _context.RemainingImageProcessingPixels - checked((long)identified.Width * identified.Height * 2));
            if (inspectionPixels < 1)
                throw ProcessingPixelLimit.Exception("Publisher image processing pixel limit exceeded before frame inspection.");
        }
        var options = new OfficeRasterDecodeOptions {
            MaxDecodedPixels = Math.Min(maximumPixels, 50_000_000),
            MaximumInspectionWorkPixels = Math.Max(1, inspectionPixels),
            MaxEncodedBytes = Math.Min(_context.Options.MaxImageBytes, 128 * 1024 * 1024),
            ImageCodec = _context.Options.ImageCodec, CancellationToken = _context.Token
        };
        if (!OfficeRasterImageDecoder.TryDecode(image.Bytes, options, out OfficeRasterImage? raster, out OfficeRasterDecodeInfo info)
            || raster == null) {
            string message = "Publisher picture effects require a valid raster within the configured pixel and codec bounds. " + info.Diagnostic;
            if (info.Failure == OfficeRasterDecodeFailure.DecodedLimit && maximumPixels <= options.MaxDecodedPixels)
                throw pixelLimit.Exception(message);
            if (info.Failure == OfficeRasterDecodeFailure.EncodedLimit && _context.Options.MaxImageBytes <= options.MaxEncodedBytes)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(PublisherLoadOptions.MaxImageBytes),
                    _context.Options.MaxImageBytes, message: message);
            if (inspectionPixels < 50_000_000 && ExceedsInspectionWork(image.Bytes, inspectionPixels))
                throw ProcessingPixelLimit.Exception(message);
            throw new InvalidDataException(message);
        }
        _context.AccountImageProcessingPixels(info.InspectedFramePixels);
        string location = PublisherEscherReader.ShapeLocation(objectId);
        if (info.FramesOrPagesDiscarded)
            _context.Add(OfficeImageExportDiagnosticCodes.SourceImageStaticFrameSelected,
                "Picture-effect projection retains the selected first image frame; remaining frames or pages are omitted from the scene. Images retains the complete native payload.",
                OfficeConversionLossKind.Omission, location);
        if (info.HdrToneMapped)
            _context.Add(global::OfficeIMO.OfficeDiagnosticCodes.ContentApproximated, OfficeRasterDecodeInfo.HdrToneMappedMessage,
                OfficeConversionLossKind.Approximation, location);
        if (info.OrientationNormalized)
            _context.Add("PUB_PICTURE_ORIENTATION_NORMALIZED", "Picture-effect decoding applies the encoded image orientation before native cropping. Publisher's orientation and crop interaction is not qualified.",
                OfficeConversionLossKind.Approximation, location);
        if (info.UsedCallerCodec)
            _context.Add(OfficeImageExportDiagnosticCodes.SourceImageDecodedByCallerCodec, "The application image codec decoded the raster for picture-effect projection.",
                OfficeConversionLossKind.None, location);
        return raster;
    }

    // A frame inventory that is well formed but larger than the remaining inspection budget is the caller's limit, not damage.
    private static bool ExceedsInspectionWork(byte[] bytes, long inspectionPixels) {
        if (!OfficeRasterContainerInspector.TryInspect(bytes, out OfficeRasterContainerInfo? container) || container == null) return false;
        long pixels = 0;
        foreach (OfficeRasterFrameInfo frame in container.Frames) {
            pixels += (long)frame.Width * frame.Height;
            if (pixels > inspectionPixels) return true;
        }
        return false;
    }

    private OfficeRasterImage DecodeMetafile(PublisherImage image, uint objectId, long maximumPixels, PixelLimit pixelLimit,
        List<OfficeDiagnostic> diagnostics) {
        var codec = new OfficeRasterImageFallbackCodec(_context.Options.ImageCodec, diagnostics, PublisherEscherReader.ShapeLocation(objectId));
        _context.Token.ThrowIfCancellationRequested();
        codec.TryDecode(image.Bytes, image.ContentType, out OfficeRasterImage? raster);
        _context.Token.ThrowIfCancellationRequested();
        if (raster == null)
            throw new InvalidDataException("Publisher application image codec exceeded the pixel limit or returned no image.");
        if ((long)raster.Width * raster.Height > maximumPixels)
            throw pixelLimit.Exception("Publisher application image codec exceeded the pixel limit or returned no image.");
        if (!diagnostics.Any(item => item.LossKind == OfficeConversionLossKind.Omission))
            diagnostics.Add(new OfficeDiagnostic("PUB_METAFILE_RASTERIZED", OfficeDiagnosticSeverity.Warning,
                "A WMF/EMF picture was rasterized. Images retains the original native payload.",
                PublisherEscherReader.ShapeLocation(objectId), "OfficeIMO.Publisher", OfficeConversionLossKind.Approximation));
        foreach (OfficeDiagnostic diagnostic in diagnostics) _context.Add(diagnostic.Code, diagnostic.Message, diagnostic.LossKind, diagnostic.Location);
        return raster;
    }
}
