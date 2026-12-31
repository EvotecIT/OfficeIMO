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

internal static partial class OfficeRasterImageEncoder {
    /// <summary>Encodes an RGBA image directly to a caller-owned writable stream.</summary>
    /// <remarks>
    /// The destination remains open after encoding. <see cref="OfficeRasterEncodingOptions.MaxEncodedBytes"/> is enforced as bytes are
    /// written, and <see cref="OfficeRasterEncodingOptions.Metadata"/>, when set, is written into the container. Cancellation and
    /// failure can leave partial output in the destination.
    /// </remarks>
    /// <param name="image">Image to encode.</param>
    /// <param name="format">Raster output format.</param>
    /// <param name="destination">Writable stream that receives the encoded bytes.</param>
    /// <param name="options">Format settings, output ceiling, and metadata.</param>
    /// <param name="cancellationToken">Cancels encoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public static void EncodeTo(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        Stream destination,
        OfficeRasterEncodingOptions? options = null,
        CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(image);
        OfficeRasterOutput.EnsureWritable(destination);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeRasterEncodingOptions effective = (options ?? new OfficeRasterEncodingOptions()).Snapshot();
        if (effective.Metadata != null) {
            byte[] encoded = EncodeWithMetadata(image, format, effective, cancellationToken);
            destination.Write(encoded, 0, encoded.Length);
            return;
        }
        EncodeTo(FitColors(image, format, effective, cancellationToken), format, destination, effective, effective.GetMaxEncodedBytes(image, format), cancellationToken);
    }

    // Engines pass the ceiling of the export they belong to.
    internal static void EncodeTo(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        Stream destination,
        OfficeRasterEncodingOptions? options,
        long maxEncodedBytes,
        CancellationToken cancellationToken = default) {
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
        EncodeToCore(image, format, guarded, options, budget, cancellationToken, checkpointObserver: null);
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
        EncodeToCore(image, format, guarded, options, budget, cancellationToken, checkpointObserver);
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static void EncodeToCore(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        Stream destination,
        OfficeRasterEncodingOptions? options,
        OfficeImageExportEncodingBudget budget,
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
            case OfficeImageExportFormat.Gif:
                OfficeGifWriter.EncodeTo(image, destination, effective.Gif, cancellationToken);
                break;
            case OfficeImageExportFormat.Avif:
                long remaining = budget.RemainingBytes;
                byte[] avif;
                try {
                    avif = OfficeAvifWriter.Encode(image, effective.Avif, remaining, cancellationToken);
                } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.ImageExportBatch) {
                    // A tile or alpha plane may also have an allowance smaller than the remaining batch.
                    long used = budget.MaxBytes - (exception.Limit ?? remaining);
                    long attempted = exception.Actual ?? remaining;
                    throw OfficeImageBatchLimit.Exceeded(nameof(OfficeImageExportOptions.MaxOutputBytes),
                        used > long.MaxValue - attempted ? long.MaxValue : used + attempted, budget.MaxBytes);
                }
                destination.Write(avif, 0, avif.Length);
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
    /// <remarks>Limits, metadata, and cancellation are those of the stream overload.</remarks>
    /// <param name="image">Image to encode.</param>
    /// <param name="format">Raster output format.</param>
    /// <param name="destination">Buffer writer that receives the encoded bytes.</param>
    /// <param name="options">Format settings, output ceiling, and metadata.</param>
    /// <param name="cancellationToken">Cancels encoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public static void EncodeTo(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        IBufferWriter<byte> destination,
        OfficeRasterEncodingOptions? options = null,
        CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(destination);
        using var stream = new OfficeBufferWriterStream(destination);
        EncodeTo(image, format, stream, options, cancellationToken);
    }
#endif
}
