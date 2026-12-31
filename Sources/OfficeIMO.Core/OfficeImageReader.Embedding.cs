using OfficeIMO.Drawing;

namespace OfficeIMO;

public static partial class OfficeImageReader {
    /// <summary>Converts HEIC still images to PNG for Office document embedding, leaving other recognized formats unchanged.</summary>
    /// <remarks>Uses an explicit request codec or the registered platform fallback. The returned array is the
    /// original caller-owned input for other formats, and a new PNG for HEIC. No system codec is redistributed.</remarks>
    /// <param name="encodedBytes">Encoded image bytes.</param>
    /// <param name="options">Decode limits and the optional codec used for HEIC.</param>
    /// <param name="info">The format and size of the returned bytes.</param>
    /// <param name="cancellationToken">Cancels identification and conversion.</param>
    /// <exception cref="NotSupportedException">The required system codec is unavailable or the HEIC profile is unsupported.</exception>
    public static byte[] NormalizeForEmbedding(byte[] encodedBytes, OfficeRasterDecodeOptions? options, out OfficeImageInfo info,
        CancellationToken cancellationToken = default) =>
        NormalizeForEmbedding(encodedBytes, options, out info, out _, cancellationToken);

    /// <summary>Also returns what the conversion of a HEIC picture approximated, for callers that write a report.</summary>
    internal static byte[] NormalizeForEmbedding(byte[] encodedBytes, OfficeRasterDecodeOptions? options, out OfficeImageInfo info,
        out OfficeRasterDecodeInfo? conversion, CancellationToken cancellationToken) {
        conversion = null;
        ArgumentNullException.ThrowIfNull(encodedBytes);
        var effective = options.WithCancellation(cancellationToken) ?? new OfficeRasterDecodeOptions();
        effective.Validate();
        effective.CancellationToken.ThrowIfCancellationRequested();
        if (encodedBytes.Length > effective.MaxEncodedBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Office, nameof(OfficeRasterDecodeOptions.MaxEncodedBytes), effective.MaxEncodedBytes, encodedBytes.Length,
                "The image exceeds the encoded-byte limit.");
        if (!TryIdentifyByContent(encodedBytes, null, effective.CancellationToken, out info))
            throw new InvalidDataException(DescribeHeifFailure(encodedBytes, effective.CancellationToken) ?? "The image is malformed or unsupported.");
        if (info.Format != OfficeImageFormat.Heic) return encodedBytes;
        if (!OfficeImagePngConverter.TryConvertToPng(encodedBytes, effective, out byte[] png, out var diagnostic)) {
            if (diagnostic.CodecUnavailableReason != OfficeRasterCodecUnavailableReason.None)
                throw new OfficeRasterDecodeException(diagnostic);
            string code = diagnostic.DiagnosticCode ?? "image-decode-failed";
            throw new NotSupportedException(code + " [" + diagnostic.CodecUnavailableReason + "]: " + diagnostic.Diagnostic);
        }
        effective.CancellationToken.ThrowIfCancellationRequested();
        if (!TryIdentifyByContent(png, null, effective.CancellationToken, out info))
            throw new InvalidDataException("The normalized HEIC image is not a valid PNG.");
        conversion = diagnostic;
        return png;
    }
}
