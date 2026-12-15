#if NET8_0_OR_GREATER
using System.Buffers;
#endif

namespace OfficeIMO.Drawing;

internal enum OfficeRasterEncodingCheckpoint {
    PngCompressionRow,
    PngFilteringBlock,
    JpegCoefficientRow,
    TiffCompressionRow,
    WebpCompressionBlock,
    PngColorSelectionBlock
}

public static partial class OfficeRasterImageEncoder {
    /// <summary>Encodes an RGBA image directly to a caller-owned writable stream.</summary>
    /// <remarks>The destination remains open after encoding.</remarks>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static void EncodeTo(
#pragma warning restore RS0026
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        Stream destination,
        OfficeRasterEncodingOptions? options = null) {
        EncodeToCore(image, format, destination, options, CancellationToken.None);
    }

    /// <summary>
    /// Encodes an RGBA image directly to a caller-owned writable stream while observing cancellation
    /// and enforcing an encoded-byte ceiling as bytes are produced.
    /// </summary>
    /// <remarks>The destination remains open after encoding.</remarks>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
    public static void EncodeTo(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        Stream destination,
        OfficeRasterEncodingOptions? options,
        long maxEncodedBytes,
        CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var budget = new OfficeImageExportEncodingBudget(maxEncodedBytes);
        EncodeTo(image, format, destination, options, budget, cancellationToken);
    }

    internal static void EncodeTo(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        Stream destination,
        OfficeRasterEncodingOptions? options,
        OfficeImageExportEncodingBudget budget,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(budget);
        using var guarded = new OfficeImageExportEncodingStream(destination, budget, cancellationToken);
        EncodeToCore(image, format, guarded, options, cancellationToken, checkpointObserver: null);
        cancellationToken.ThrowIfCancellationRequested();
    }

    internal static void EncodeTo(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        Stream destination,
        OfficeRasterEncodingOptions? options,
        long maxEncodedBytes,
        CancellationToken cancellationToken,
        Action<OfficeRasterEncodingCheckpoint> checkpointObserver) {
        ArgumentNullException.ThrowIfNull(checkpointObserver);
        var budget = new OfficeImageExportEncodingBudget(maxEncodedBytes);
        using var guarded = new OfficeImageExportEncodingStream(destination, budget, cancellationToken);
        EncodeToCore(image, format, guarded, options, cancellationToken, checkpointObserver);
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static void EncodeToCore(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        Stream destination,
        OfficeRasterEncodingOptions? options,
        CancellationToken cancellationToken,
        Action<OfficeRasterEncodingCheckpoint>? checkpointObserver = null) {
        ArgumentNullException.ThrowIfNull(image);
        OfficeRasterOutput.EnsureWritable(destination);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeRasterEncodingOptions effective =
            (options ?? new OfficeRasterEncodingOptions()).Resolve(format);

        switch (format) {
            case OfficeImageExportFormat.Png:
                OfficePngWriter.EncodeTo(
                    image,
                    destination,
                    effective.Png ?? throw new InvalidOperationException("PNG encoding options cannot be null."),
                    cancellationToken,
                    checkpointObserver);
                break;
            case OfficeImageExportFormat.Jpeg:
                OfficeJpegCodec.EncodeTo(
                    image,
                    destination,
                    effective.Jpeg ?? throw new InvalidOperationException("JPEG encoding options cannot be null."),
                    cancellationToken,
                    checkpointObserver);
                break;
            case OfficeImageExportFormat.Tiff:
                OfficeTiffCodec.EncodeTo(
                    image,
                    destination,
                    effective.Tiff ?? throw new InvalidOperationException("TIFF encoding options cannot be null."),
                    cancellationToken,
                    checkpointObserver);
                break;
            case OfficeImageExportFormat.Webp:
                OfficeWebpCodec.EncodeTo(
                    image,
                    destination,
                    effective.Webp,
                    effective.Webp.WritePhysicalResolution ? effective.Webp.DpiX : (double?)null,
                    effective.Webp.WritePhysicalResolution ? effective.Webp.DpiY : (double?)null,
                    cancellationToken,
                    checkpointObserver);
                break;
            case OfficeImageExportFormat.Svg:
                throw new ArgumentException("SVG output requires a vector renderer.", nameof(format));
            case OfficeImageExportFormat.Bmp:
                OfficeBmpWriter.EncodeTo(image, destination, effective, cancellationToken);
                break;
            case OfficeImageExportFormat.Pbm:
                OfficePortableMapCodec.EncodePbmTo(image, destination, cancellationToken);
                break;
            case OfficeImageExportFormat.Tga:
                OfficeTgaCodec.EncodeTo(image, destination, cancellationToken);
                break;
            case OfficeImageExportFormat.Icon:
                byte[] icon = OfficeIconEncoder.Encode(new[] { image }, effective, cancellationToken);
                destination.Write(icon, 0, icon.Length);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(format));
        }
        cancellationToken.ThrowIfCancellationRequested();
    }

#if NET8_0_OR_GREATER
    /// <summary>Encodes an RGBA image directly to a caller-owned buffer writer.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static void EncodeTo(
#pragma warning restore RS0026
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        IBufferWriter<byte> destination,
        OfficeRasterEncodingOptions? options = null) {
        ArgumentNullException.ThrowIfNull(destination);
        using var stream = new OfficeBufferWriterStream(destination);
        EncodeTo(image, format, stream, options);
    }
#endif
}
