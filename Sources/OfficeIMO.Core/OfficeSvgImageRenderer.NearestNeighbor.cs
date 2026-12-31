namespace OfficeIMO.Drawing;

// Retained for the existing HTML/PDF adapter's fallback catch. Nearest-neighbour
// SVG export embeds images and no longer raises a vectorization limit.
internal sealed class OfficeSvgImageVectorizationLimitException : InvalidOperationException {
    internal OfficeSvgImageVectorizationLimitException()
        : base("SVG nearest-neighbor image export exceeds the supported vectorization limit.") { }
}


internal static partial class OfficeSvgImageRenderer {
    // Keep the nearest-neighbor decoder's admission, static-frame selection,
    // caller-codec provenance and placeholder contracts. Only the final SVG
    // representation changes from pixel rectangles to one embedded image.
    internal static bool TryGetNearestEmbeddedImage(string? contentType, byte[] bytes,
        IOfficeRasterImageCodec? imageCodec, CancellationToken token, out string embeddedType, out byte[] embedded) {
        embeddedType = string.Empty;
        embedded = Array.Empty<byte>();
        if (!TryDecodeRasterForSvg(bytes, contentType, imageCodec, token, out OfficeRasterImage? raster,
                out bool useDecodedPayload, out string? colorNote) || raster == null) return false;
        if (!useDecodedPayload && TryResolveEmbeddableContentType(contentType, bytes, null, out string nativeType)) {
            embeddedType = nativeType;
            embedded = bytes;
        } else {
            if (colorNote != null) (imageCodec as OfficeRasterImageFallbackCodec)?.AddColorNoteDiagnostic(colorNote);
            embeddedType = "image/png";
            embedded = OfficePngWriter.Encode(raster, cancellationToken: token);
        }
        return true;
    }
}
