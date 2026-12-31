namespace OfficeIMO.Drawing;

internal static partial class OfficeSvgImageRenderer {
    /// <summary>Uses inspected source pixels before considering a final SVG placeholder or custom-format codec.</summary>
    /// <remarks>A color note concerns the decoded pixels only, so the caller reports it when it writes them instead of the original file.</remarks>
    internal static bool TryDecodeRasterForSvg(byte[] bytes, string? contentType,
        IOfficeRasterImageCodec? imageCodec, CancellationToken cancellationToken, out OfficeRasterImage? raster, out bool useDecodedPayload, out string? colorNote) {
        useDecodedPayload = true;
        colorNote = null;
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
            colorNote = info.ColorNote;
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
        if (fallback != null && OfficeImageReader.DescribeHeifFailure(bytes, cancellationToken) != null) {
            fallback.AddDecodeOmissionDiagnostic(info.Diagnostic!);
            return false;
        }
        if (OfficeImageInfo.FromContentType(contentType) == OfficeImageFormat.Heic ||
            !OfficeRasterImageDecoder.CanUseUninspectedCallerCodec(bytes, options, info) || imageCodec == null)
            return false;
        bool decoded = imageCodec.TryDecode((byte[])bytes.Clone(), contentType, out raster) && raster != null;
        cancellationToken.ThrowIfCancellationRequested();
        return decoded;
    }
}
