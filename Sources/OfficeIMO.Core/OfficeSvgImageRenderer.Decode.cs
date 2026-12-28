namespace OfficeIMO.Drawing;

internal static partial class OfficeSvgImageRenderer {
    /// <summary>Uses inspected source pixels before considering a final SVG placeholder or custom-format codec.</summary>
    internal static bool TryDecodeRasterForSvg(byte[] bytes, string? contentType,
        IOfficeRasterImageCodec? imageCodec, CancellationToken cancellationToken, out OfficeRasterImage? raster, out bool useDecodedPayload) {
        useDecodedPayload = true;
        var fallback = imageCodec as OfficeRasterImageFallbackCodec;
        var options = new OfficeRasterDecodeOptions {
            ImageCodec = fallback != null ? fallback.SourceCodec : imageCodec,
            CancellationToken = cancellationToken
        };
        if (OfficeRasterImageDecoder.TryDecode(bytes, options, out raster, out OfficeRasterDecodeInfo info) && raster != null) {
            if (info.AnimationDiscarded || info.FramesOrPagesDiscarded) fallback?.AddStaticFrameDiagnostic(info);
            if (info.UsedCallerCodec) fallback?.AddCallerCodecDiagnostic(contentType);
            useDecodedPayload = info.Format is OfficeImageFormat.Heic or OfficeImageFormat.Emf or OfficeImageFormat.Wmf || info.UsedCallerCodec || info.AnimationDiscarded || info.FramesOrPagesDiscarded;
            // AVIF and HEIC are never embedded as they are, so the SVG always gets the tone-mapped pixels.
            if (info.OmittedContent != null) fallback?.AddMetafileOmissionDiagnostic(info.OmittedContent);
            // PNG, JPEG and WebP files are mostly embedded with their profile, which the viewer applies.
            if (info.ColorNote is string note && (useDecodedPayload || info.Format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Webp)))
                fallback?.AddColorNoteDiagnostic(note);
            return true;
        }
        cancellationToken.ThrowIfCancellationRequested();
        // Placeholders represent loss, not decoded source pixels. Their dimensions
        // must never participate in the shared container's source validation.
        if (fallback != null && info.Container != null) {
            fallback.AddCodecUnavailableDiagnostic(info);
            raster = fallback.CreateFallbackImage(contentType, Math.Min(32, info.Container.CanvasWidth),
                Math.Min(32, info.Container.CanvasHeight), info.Diagnostic);
            return true;
        }
        if (OfficeImageInfo.FromContentType(contentType) == OfficeImageFormat.Heic ||
            !OfficeRasterImageDecoder.CanUseUninspectedCallerCodec(bytes, options, info) || imageCodec == null)
            return false;
        bool decoded = imageCodec.TryDecode((byte[])bytes.Clone(), contentType, out raster) && raster != null;
        cancellationToken.ThrowIfCancellationRequested();
        return decoded;
    }
}
