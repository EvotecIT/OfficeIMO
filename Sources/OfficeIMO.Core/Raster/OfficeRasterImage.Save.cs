using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeRasterImage {
    private static readonly OfficeImageExportFormat[] ExtensionFormats = {
        OfficeImageExportFormat.Png, OfficeImageExportFormat.Jpeg, OfficeImageExportFormat.Tiff, OfficeImageExportFormat.Webp,
        OfficeImageExportFormat.Bmp, OfficeImageExportFormat.Pbm, OfficeImageExportFormat.Tga, OfficeImageExportFormat.Icon, OfficeImageExportFormat.Gif,
        OfficeImageExportFormat.Avif,
        OfficeImageExportFormat.Svg
    };

    /// <summary>Encodes the image in the format named by the file extension, writes the file and returns the save report.</summary>
    /// <remarks>
    /// The file is staged and then replaces an existing file in one step; missing folders are created.
    /// An extension without a raster encoder (including <c>.svg</c>) throws <see cref="NotSupportedException"/>.
    /// <see cref="OfficeRasterEncodingOptions.Metadata"/> is written when set. Otherwise only the RGB color profile of the image's own <see cref="Metadata"/> is written,
    /// to PNG, JPEG, WebP, TIFF and AVIF. Other formats, and pictures with a gray profile, are converted to sRGB for the file. Set <see cref="Metadata"/> to null, or
    /// pass own metadata, to write the stored color values without that.
    /// </remarks>
    /// <param name="path">Destination file. Its extension selects the format: .png, .jpg/.jpeg, .tif/.tiff, .webp, .avif, .gif, .bmp, .pbm, .tga or .ico.</param>
    /// <param name="options">Format settings, output limit and metadata.</param>
    /// <param name="cancellationToken">Cancels encoding and prevents the file from being replaced when observed before commit.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public OfficeConversionReport Save(string path, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var saved = new OfficeSaveReport(ReportFormat);
        OfficeImageExportFormat format = GetFormatFromPath(path);
        OfficeImageFileWriter.WriteAllBytes(path, ToBytes(format, options, cancellationToken), cancellationToken);
        OfficeDeepSamples.ReportReduction(saved, SourceBits, format);
        return saved.ToPath(path, 1);
    }

    /// <summary>Encodes the image in the requested format, writes it to a stream, leaving the stream open, and returns the save report.</summary>
    /// <remarks>
    /// <see cref="OfficeImageExportFormat.Svg"/> throws <see cref="NotSupportedException"/>. Cancellation or failure can leave partial output in the stream.
    /// </remarks>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="format">Raster output format.</param>
    /// <param name="options">Format settings, output limit and metadata.</param>
    /// <param name="cancellationToken">Cancels encoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public OfficeConversionReport Save(Stream stream, OfficeImageExportFormat format, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var saved = new OfficeSaveReport(ReportFormat);
        EnsureEncodable(format);
        OfficeRasterImageEncoder.EncodeTo(this, format, stream, options, cancellationToken);
        OfficeDeepSamples.ReportReduction(saved, SourceBits, format);
        return saved.ToStream(ReportTarget(format), 1);
    }

    /// <summary>Encodes the image in the requested format and returns the encoded bytes.</summary>
    /// <remarks><see cref="OfficeImageExportFormat.Svg"/> throws <see cref="NotSupportedException"/>.</remarks>
    /// <param name="format">Raster output format.</param>
    /// <param name="options">Format settings, output limit and metadata.</param>
    /// <param name="cancellationToken">Cancels encoding.</param>
    public byte[] ToBytes(OfficeImageExportFormat format, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureEncodable(format);
        return OfficeRasterImageEncoder.Encode(this, format, options, cancellationToken);
    }

    /// <summary>Encodes the image in the format named by the file extension and writes the file asynchronously.</summary>
    /// <remarks>Encoding runs on the calling thread; the file is written asynchronously. Otherwise as <see cref="Save(string, OfficeRasterEncodingOptions, CancellationToken)"/>.</remarks>
    /// <param name="path">Destination file. Its extension selects the format.</param>
    /// <param name="options">Format settings, output limit and metadata.</param>
    /// <param name="cancellationToken">Cancels encoding and writing.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public async Task<OfficeConversionReport> SaveAsync(string path, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var saved = new OfficeSaveReport(ReportFormat);
        OfficeImageExportFormat format = GetFormatFromPath(path);
        await OfficeImageFileWriter.WriteAllBytesAsync(path, ToBytes(format, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeDeepSamples.ReportReduction(saved, SourceBits, format);
        return saved.ToPath(path, 1);
    }

    /// <summary>Encodes the image in the requested format and writes it to a stream asynchronously, leaving the stream open.</summary>
    /// <remarks>Encoding runs on the calling thread; the bytes are written asynchronously. Otherwise as <see cref="Save(Stream, OfficeImageExportFormat, OfficeRasterEncodingOptions, CancellationToken)"/>.</remarks>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="format">Raster output format.</param>
    /// <param name="options">Format settings, output limit and metadata.</param>
    /// <param name="cancellationToken">Cancels encoding and writing.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, OfficeImageExportFormat format, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var saved = new OfficeSaveReport(ReportFormat);
        OfficeRasterOutput.EnsureWritable(stream);
        byte[] bytes = ToBytes(format, options, cancellationToken);
        await stream.WriteAsync(bytes, 0, bytes.Length, cancellationToken).ConfigureAwait(false);
        OfficeDeepSamples.ReportReduction(saved, SourceBits, format);
        return saved.ToStream(ReportTarget(format), 1);
    }

    /// <summary>The source format a save report names.</summary>
    internal const string ReportFormat = "Image";

    /// <summary>The target a stream save report names.</summary>
    internal static string ReportTarget(OfficeImageExportFormat format) => format.ToString().ToUpperInvariant();

    /// <summary>Returns the raster format whose conventional extension the path uses.</summary>
    /// <exception cref="NotSupportedException">The extension is missing, unknown, or names a format without a raster encoder.</exception>
    internal static OfficeImageExportFormat GetFormatFromPath(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string extension = Path.GetExtension(path);
        foreach (OfficeImageExportFormat format in ExtensionFormats) {
            if (!format.HasFileExtension(extension)) continue;
            EnsureEncodable(format);
            return format;
        }
        throw new NotSupportedException(string.IsNullOrEmpty(extension)
            ? "The path has no extension, so the image format is unknown. Use .png, .jpg, .tif, .webp, .avif, .gif, .bmp, .pbm, .tga or .ico."
            : "No raster image encoder writes '" + extension + "' files. Use .png, .jpg, .tif, .webp, .avif, .gif, .bmp, .pbm, .tga or .ico.");
    }

    internal static void EnsureEncodable(OfficeImageExportFormat format) {
        if (format == OfficeImageExportFormat.Svg) {
            throw new NotSupportedException("SVG is a vector format and cannot be encoded from raster pixels.");
        }
        if (!format.IsRaster()) throw new NotSupportedException("The image format " + format + " has no raster encoder.");
    }
}
