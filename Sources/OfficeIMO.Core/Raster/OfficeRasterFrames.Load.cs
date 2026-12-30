using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeRasterFrames {
    /// <summary>Loads every frame of an animation or every page of a multi-page image file.</summary>
    /// <remarks>
    /// <see cref="OfficeRasterDecodeOptions.MaxFrames"/> limits the frame or page count and <see cref="OfficeRasterDecodeOptions.MaxDecodedPixels"/>
    /// the whole sequence. GIF, APNG and WebP frames are fully composed canvases. A single-frame file loads as one frame. Unsupported or
    /// malformed input throws <see cref="InvalidDataException"/>; input over a limit in the options throws <see cref="OfficeLimitExceededException"/>. <see cref="DecodeInfo"/> describes the source.
    /// </remarks>
    /// <param name="path">Image file to read.</param>
    /// <param name="options">Limits and codec policy. <see cref="OfficeRasterDecodeOptions.FrameIndex"/> must be zero.</param>
    /// <param name="cancellationToken">Cancels reading and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterFrames Load(string path, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        using FileStream stream = OfficeRasterImage.OpenRead(path, useAsync: false);
        return Load(stream, options, cancellationToken);
    }

    /// <summary>Loads every frame or page from a stream, leaving it open and returning a seekable stream to its starting position.</summary>
    /// <remarks>Limits and failures are those of <see cref="Load(string, OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
    /// <param name="stream">Readable stream positioned at the encoded image.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterFrames Load(Stream stream, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        OfficeRasterDecodeOptions effective = OfficeRasterImage.Effective(options, cancellationToken, allFrames: true);
        byte[] bytes = OfficeRasterImage.ReadEncoded(stream, effective, out long retained);
        return LoadCore(bytes, effective.WithAdditionalRetainedManagedBytes(retained));
    }

    /// <summary>Loads every frame or page from encoded image bytes.</summary>
    /// <remarks>Limits and failures are those of <see cref="Load(string, OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
    /// <param name="bytes">Encoded image.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterFrames Load(ReadOnlyMemory<byte> bytes, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        byte[] array = OfficeRasterImage.ReadEncoded(bytes, options, cancellationToken, out OfficeRasterDecodeOptions effective, allFrames: true);
        return LoadCore(array, effective);
    }

    /// <summary>Reads an image file asynchronously and loads every frame or page.</summary>
    /// <remarks>Reading is asynchronous; decoding runs on the calling thread once the bytes are read.</remarks>
    /// <param name="path">Image file to read.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static async Task<OfficeRasterFrames> LoadAsync(string path, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        using FileStream stream = OfficeRasterImage.OpenRead(path, useAsync: true);
        return await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reads a stream asynchronously and loads every frame or page, leaving the stream open.</summary>
    /// <param name="stream">Readable stream positioned at the encoded image.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static async Task<OfficeRasterFrames> LoadAsync(Stream stream, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        OfficeRasterDecodeOptions effective = OfficeRasterImage.Effective(options, cancellationToken, allFrames: true);
        var (bytes, retained) = await OfficeRasterImage.ReadEncodedAsync(stream, effective.MaxEncodedBytes, cancellationToken).ConfigureAwait(false);
        return LoadCore(bytes, effective.WithAdditionalRetainedManagedBytes(retained));
    }

    /// <summary>Attempts to load every frame or page from encoded image bytes.</summary>
    /// <remarks>Returns <see langword="false"/> for unsupported, malformed or over-limit input. Cancellation and invalid options still throw.</remarks>
    /// <param name="bytes">Encoded image. A null or empty array returns <see langword="false"/>.</param>
    /// <param name="frames">The loaded frames on success, otherwise null.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels decoding.</param>
    public static bool TryLoad(ReadOnlyMemory<byte> bytes, out OfficeRasterFrames? frames, OfficeRasterDecodeOptions? options = null,
        CancellationToken cancellationToken = default) {
        if (!OfficeRasterImage.TryReadEncoded(bytes, options, cancellationToken, out byte[] array, out OfficeRasterDecodeOptions effective, allFrames: true) ||
            !OfficeRasterImageDecoder.TryDecodeFrames(array, effective.WithSourceColors(), out frames, out OfficeRasterDecodeInfo info) || frames == null) {
            frames = null;
            return false;
        }
        ReadColorProfiles(array, frames, info, effective);
        frames.DecodeInfo = info;
        return true;
    }

    /// <summary>Encodes the frames in the format named by the file extension and writes the file.</summary>
    /// <remarks>
    /// GIF and WebP store several frames as an animation with their durations and <see cref="PlayCount"/>; the frames must have the same
    /// size, otherwise an <see cref="ArgumentException"/> is thrown. GIF rounds durations to hundredths of a second and WebP to milliseconds,
    /// carrying the rounding error into the next frame. Nonzero durations stay at least 1 ms in WebP, and in GIF at least 10 ms, or 20 ms when
    /// longer than 10 ms, so very short frames can make the animation longer. TIFF stores frames as pages and icons as entries. Other formats throw <see cref="NotSupportedException"/> for more than
    /// one frame. A single frame is written as a still image in any raster format. The file replaces an existing file in one step.
    /// </remarks>
    /// <param name="path">Destination file. Its extension selects the format.</param>
    /// <param name="options">Format settings, output limit and metadata for the first page.</param>
    /// <param name="cancellationToken">Cancels encoding and prevents the file from being replaced when observed before commit.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public OfficeConversionReport Save(string path, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var saved = new OfficeSaveReport(OfficeRasterImage.ReportFormat);
        OfficeImageExportFormat format = OfficeRasterImage.GetFormatFromPath(path);
        OfficeImageFileWriter.WriteAllBytes(path, ToBytes(format, options, cancellationToken), cancellationToken);
        OfficeDeepSamples.ReportReduction(saved, SourceBits, format);
        return saved.ToPath(path, Count);
    }

    /// <summary>Encodes the frames in the requested format and writes them to a stream, leaving the stream open.</summary>
    /// <remarks>Format support is that of <see cref="Save(string, OfficeRasterEncodingOptions, CancellationToken)"/>.</remarks>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="format">Raster output format.</param>
    /// <param name="options">Format settings, output limit and metadata for the first page.</param>
    /// <param name="cancellationToken">Cancels encoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public OfficeConversionReport Save(Stream stream, OfficeImageExportFormat format, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var saved = new OfficeSaveReport(OfficeRasterImage.ReportFormat);
        OfficeRasterOutput.EnsureWritable(stream);
        byte[] bytes = ToBytes(format, options, cancellationToken);
        stream.Write(bytes, 0, bytes.Length);
        OfficeDeepSamples.ReportReduction(saved, SourceBits, format);
        return saved.ToStream(OfficeRasterImage.ReportTarget(format), Count);
    }

    /// <summary>Encodes the frames in the requested format and returns the encoded bytes.</summary>
    /// <remarks>Format support is that of <see cref="Save(string, OfficeRasterEncodingOptions, CancellationToken)"/>.</remarks>
    /// <param name="format">Raster output format.</param>
    /// <param name="options">Format settings, output limit and metadata for the first page.</param>
    /// <param name="cancellationToken">Cancels encoding.</param>
    public byte[] ToBytes(OfficeImageExportFormat format, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeRasterImage.EnsureEncodable(format);
        return OfficeRasterImageEncoder.EncodeFrames(this, format, options, cancellationToken);
    }

    /// <summary>Encodes the frames in the format named by the file extension and writes the file asynchronously.</summary>
    /// <remarks>Encoding runs on the calling thread; the file is written asynchronously.</remarks>
    /// <param name="path">Destination file. Its extension selects the format.</param>
    /// <param name="options">Format settings, output limit and metadata for the first page.</param>
    /// <param name="cancellationToken">Cancels encoding and writing.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public async Task<OfficeConversionReport> SaveAsync(string path, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var saved = new OfficeSaveReport(OfficeRasterImage.ReportFormat);
        OfficeImageExportFormat format = OfficeRasterImage.GetFormatFromPath(path);
        await OfficeImageFileWriter.WriteAllBytesAsync(path, ToBytes(format, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeDeepSamples.ReportReduction(saved, SourceBits, format);
        return saved.ToPath(path, Count);
    }

    /// <summary>Encodes the frames in the requested format and writes them to a stream asynchronously, leaving the stream open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="format">Raster output format.</param>
    /// <param name="options">Format settings, output limit and metadata for the first page.</param>
    /// <param name="cancellationToken">Cancels encoding and writing.</param>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, OfficeImageExportFormat format, OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        var saved = new OfficeSaveReport(OfficeRasterImage.ReportFormat);
        OfficeRasterOutput.EnsureWritable(stream);
        byte[] bytes = ToBytes(format, options, cancellationToken);
        await stream.WriteAsync(bytes, 0, bytes.Length, cancellationToken).ConfigureAwait(false);
        OfficeDeepSamples.ReportReduction(saved, SourceBits, format);
        return saved.ToStream(OfficeRasterImage.ReportTarget(format), Count);
    }

    private int SourceBits => _frames.Max(static frame => frame.Image.SourceBits);

    private static OfficeRasterFrames LoadCore(byte[] bytes, OfficeRasterDecodeOptions options) {
        if (!OfficeRasterImageDecoder.TryDecodeFrames(bytes, options.WithSourceColors(), out OfficeRasterFrames? frames, out OfficeRasterDecodeInfo info) || frames == null) {
            throw OfficeRasterImageDecoder.DecodeException(info, options);
        }
        ReadColorProfiles(bytes, frames, info, options);
        frames.DecodeInfo = info;
        return frames;
    }

    /// <summary>The pixels have the stored colors, so each frame gets the profile that describes them. TIFF pages have their own, other frames share one.</summary>
    private static void ReadColorProfiles(byte[] bytes, OfficeRasterFrames frames, OfficeRasterDecodeInfo info, OfficeRasterDecodeOptions options) {
        long retained = options.RetainedManagedBytes;
        foreach (OfficeRasterFrame frame in frames) retained += frame.Image.PixelBuffer.LongLength;
        OfficeImageMetadata? previous = null;
        for (int index = 0; index < frames.Count; index++) {
            OfficeImageMetadata? metadata = index > 0 && info.Format != OfficeImageFormat.Tiff ? previous
                : OfficeRasterImage.ReadColorProfile(bytes, info, retained, index, options.CancellationToken);
            byte[]? profile = metadata?.IccProfileData;
            if (metadata == null || profile == null) {
                previous = null;
                continue;
            }
            // Frames with equal profiles share the bytes, but not the object, which callers can change.
            if (previous?.IccProfileData is { } known && known.AsSpan().SequenceEqual(profile)) profile = known;
            else retained += profile.LongLength;
            previous = OfficeImageMetadata.FromColorProfile(profile);
            previous.IccProfileIsUnrelated = metadata.IccProfileIsUnrelated;
            frames[index].Image.Metadata = previous;
        }
    }
}
