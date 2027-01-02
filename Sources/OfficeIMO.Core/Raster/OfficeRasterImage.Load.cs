using System.Runtime.InteropServices;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeRasterImage {
    /// <summary>Loads one frame or page of an image file.</summary>
    /// <remarks>
    /// <see cref="OfficeRasterDecodeOptions.FrameIndex"/> selects the frame or page; use <see cref="OfficeRasterFrames.Load(string, OfficeRasterDecodeOptions, CancellationToken)"/>
    /// for all of them. Unsupported or malformed input throws <see cref="InvalidDataException"/>; a missing licensed system codec throws
    /// <see cref="OfficeRasterDecodeException"/>. Input over a limit in the options throws <see cref="OfficeLimitExceededException"/>, which names it. <see cref="DecodeInfo"/> and <see cref="Metadata"/> describe the source.
    /// </remarks>
    /// <param name="path">Image file to read.</param>
    /// <param name="options">Frame selection, limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterImage Load(string path, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        using FileStream stream = OpenRead(path, useAsync: false);
        return Load(stream, options, cancellationToken);
    }

    /// <summary>Loads one frame or page from a stream, leaving it open and returning a seekable stream to its starting position.</summary>
    /// <remarks>Frame selection, failures and evidence are those of <see cref="Load(string, OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
    /// <param name="stream">Readable stream positioned at the encoded image.</param>
    /// <param name="options">Frame selection, limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterImage Load(Stream stream, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        OfficeRasterDecodeOptions effective = Effective(options, cancellationToken);
        byte[] bytes = ReadEncoded(stream, effective, out long retained);
        return LoadCore(bytes, effective.WithAdditionalRetainedManagedBytes(retained), cancellationToken);
    }

    /// <summary>Loads one frame or page from encoded image bytes.</summary>
    /// <remarks>Frame selection, failures and evidence are those of <see cref="Load(string, OfficeRasterDecodeOptions, CancellationToken)"/>.
    /// A <see cref="T:byte[]"/> converts to this parameter without a copy.</remarks>
    /// <param name="bytes">Encoded image.</param>
    /// <param name="options">Frame selection, limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterImage Load(ReadOnlyMemory<byte> bytes, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        byte[] array = ReadEncoded(bytes, options, cancellationToken, out OfficeRasterDecodeOptions effective);
        return LoadCore(array, effective, cancellationToken);
    }

    /// <summary>Reads an image file asynchronously and loads one frame or page.</summary>
    /// <remarks>Reading is asynchronous; decoding runs on the calling thread once the bytes are read.
    /// Frame selection, failures and evidence are those of <see cref="Load(string, OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
    /// <param name="path">Image file to read.</param>
    /// <param name="options">Frame selection, limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static async Task<OfficeRasterImage> LoadAsync(string path, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        using FileStream stream = OpenRead(path, useAsync: true);
        return await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reads a stream asynchronously and loads one frame or page, leaving the stream open.</summary>
    /// <remarks>A seekable stream returns to its starting position. Failures are those of <see cref="Load(string, OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
    /// <param name="stream">Readable stream positioned at the encoded image.</param>
    /// <param name="options">Frame selection, limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static async Task<OfficeRasterImage> LoadAsync(Stream stream, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        OfficeRasterDecodeOptions effective = Effective(options, cancellationToken);
        var (bytes, retained) = await ReadEncodedAsync(stream, effective.MaxEncodedBytes, cancellationToken).ConfigureAwait(false);
        return LoadCore(bytes, effective.WithAdditionalRetainedManagedBytes(retained), cancellationToken);
    }

    /// <summary>Attempts to load one frame or page from encoded image bytes.</summary>
    /// <remarks>Returns <see langword="false"/> for unsupported, malformed or over-limit input. Cancellation and invalid options still throw.</remarks>
    /// <param name="bytes">Encoded image. A null or empty array returns <see langword="false"/>.</param>
    /// <param name="image">The loaded image on success, otherwise null.</param>
    /// <param name="options">Frame selection, limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels decoding.</param>
    public static bool TryLoad(ReadOnlyMemory<byte> bytes, out OfficeRasterImage? image, OfficeRasterDecodeOptions? options = null,
        CancellationToken cancellationToken = default) {
        if (!TryReadEncoded(bytes, options, cancellationToken, out byte[] array, out OfficeRasterDecodeOptions effective) ||
            !OfficeRasterImageDecoder.TryDecode(array, effective.WithSourceColors(), out image, out OfficeRasterDecodeInfo info) || image == null) {
            image = null;
            return false;
        }
        image.DecodeInfo = info;
        image.Metadata = ReadMetadata(array, image, info, effective, cancellationToken);
        return true;
    }

    /// <summary>Reads the format, canvas size and frame or page list of an image file without decoding its pixels.</summary>
    /// <remarks>Payloads are still validated. Unsupported or malformed input throws <see cref="InvalidDataException"/>; input over a limit in the options throws <see cref="OfficeLimitExceededException"/>.</remarks>
    /// <param name="path">Image file to read.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and inspection.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterContainerInfo Inspect(string path, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        using FileStream stream = OpenRead(path, useAsync: false);
        return Inspect(stream, options, cancellationToken);
    }

    /// <summary>Reads the format, canvas size and frame or page list from a stream without decoding pixels, leaving it open.</summary>
    /// <remarks>A seekable stream returns to its starting position. Failures are those of <see cref="Inspect(string, OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
    /// <param name="stream">Readable stream positioned at the encoded image.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading and inspection.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterContainerInfo Inspect(Stream stream, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        OfficeRasterDecodeOptions effective = Effective(options, cancellationToken);
        byte[] bytes = ReadEncoded(stream, effective, out long retained);
        return InspectCore(bytes, effective.WithAdditionalRetainedManagedBytes(retained));
    }

    /// <summary>Reads the format, canvas size and frame or page list from encoded bytes without decoding pixels.</summary>
    /// <remarks>Failures are those of <see cref="Inspect(string, OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
    /// <param name="bytes">Encoded image.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels inspection.</param>
#pragma warning disable RS0026 // Overloads differ by the required source type; optional parameters stay last.
    public static OfficeRasterContainerInfo Inspect(ReadOnlyMemory<byte> bytes, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        byte[] array = ReadEncoded(bytes, options, cancellationToken, out OfficeRasterDecodeOptions effective);
        return InspectCore(array, effective);
    }

    /// <summary>Attempts to read the format, canvas size and frame or page list from encoded bytes without decoding pixels.</summary>
    /// <remarks>Returns <see langword="false"/> for unsupported or malformed input. Cancellation and invalid options still throw.</remarks>
    /// <param name="bytes">Encoded image. A null or empty array returns <see langword="false"/>.</param>
    /// <param name="container">The frame and page inventory on success, otherwise null.</param>
    /// <param name="options">Limits and codec policy.</param>
    /// <param name="cancellationToken">Cancels inspection.</param>
    public static bool TryInspect(ReadOnlyMemory<byte> bytes, out OfficeRasterContainerInfo? container, OfficeRasterDecodeOptions? options = null,
        CancellationToken cancellationToken = default) {
        container = null;
        return TryReadEncoded(bytes, options, cancellationToken, out byte[] array, out OfficeRasterDecodeOptions effective) &&
            OfficeRasterContainerInspector.TryInspect(array, effective, out container, cancellationToken);
    }

    private static OfficeRasterContainerInfo InspectCore(byte[] bytes, OfficeRasterDecodeOptions options) {
        if (!OfficeRasterContainerInspector.TryInspect(bytes, options, out OfficeRasterContainerInfo? container, out bool exceedsPixelLimit) || container == null) {
            if (exceedsPixelLimit) throw OfficeRasterImageDecoder.PixelLimitExceeded(options);
            throw new InvalidDataException("The image container is unsupported, malformed, or exceeds the memory limit.");
        }
        return container;
    }

    private static OfficeRasterImage LoadCore(byte[] bytes, OfficeRasterDecodeOptions options, CancellationToken cancellationToken) {
        if (!OfficeRasterImageDecoder.TryDecode(bytes, options.WithSourceColors(), out OfficeRasterImage? image, out OfficeRasterDecodeInfo info) || image == null) {
            throw OfficeRasterImageDecoder.DecodeException(info, options);
        }
        image.DecodeInfo = info;
        image.Metadata = ReadMetadata(bytes, image, info, options, cancellationToken);
        return image;
    }

    internal static OfficeRasterDecodeOptions Effective(OfficeRasterDecodeOptions? options, CancellationToken cancellationToken, bool allFrames = false) {
        OfficeRasterDecodeOptions effective = options.WithCancellation(cancellationToken) ?? new OfficeRasterDecodeOptions();
        effective.Validate();
        effective.CancellationToken.ThrowIfCancellationRequested();
        if (allFrames && effective.FrameIndex != 0) throw new ArgumentException("All-frame decoding requires FrameIndex zero.", nameof(options));
        return effective;
    }

    internal static FileStream OpenRead(string path, bool useAsync) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920,
            useAsync ? FileOptions.Asynchronous | FileOptions.SequentialScan : FileOptions.SequentialScan);
    }

    internal static byte[] ReadEncoded(ReadOnlyMemory<byte> bytes, OfficeRasterDecodeOptions? options,
        CancellationToken cancellationToken, out OfficeRasterDecodeOptions effective, bool allFrames = false) {
        if (!TryReadEncoded(bytes, options, cancellationToken, out byte[] array, out effective, allFrames)) {
            if (bytes.Length > effective.MaxEncodedBytes) throw OfficeBoundedStreamReader.EncodedLimitExceeded(effective.MaxEncodedBytes);
            throw new InvalidDataException("The image is empty or exceeds the memory limit.");
        }
        return array;
    }

    internal static bool TryReadEncoded(ReadOnlyMemory<byte> bytes, OfficeRasterDecodeOptions? options,
        CancellationToken cancellationToken, out byte[] array, out OfficeRasterDecodeOptions effective, bool allFrames = false) {
        effective = Effective(options, cancellationToken, allFrames);
        array = Array.Empty<byte>();
        if (bytes.IsEmpty || bytes.Length > effective.MaxEncodedBytes) return false;

        // A custom memory owner may expose only the slice length. Count at least that much while copying.
        long retained = bytes.Length;
        if (MemoryMarshal.TryGetArray(bytes, out ArraySegment<byte> segment) && segment.Array != null) {
            if (segment.Offset == 0 && segment.Count == segment.Array.Length) {
                array = segment.Array;
                return true;
            }
            retained = segment.Array.LongLength;
        }
        if (effective.RetainedManagedBytes > OfficeRasterGuards.MaxDecodedBytes - retained ||
            !OfficeBoundedStreamReader.IsMemoryCopyWithinLimit(effective.RetainedManagedBytes + retained, bytes.Length)) return false;
        effective = effective.WithAdditionalRetainedManagedBytes(retained);
        array = bytes.ToArray();
        return true;
    }

    internal static byte[] ReadEncoded(Stream stream, OfficeRasterDecodeOptions options, out long retainedManagedBytes) {
        ArgumentNullException.ThrowIfNull(stream);
        long position = stream.CanSeek ? stream.Position : 0L;
        try {
            if (!OfficeBoundedStreamReader.TryRead(stream, options.MaxEncodedBytes, options.CancellationToken, out byte[] bytes, out retainedManagedBytes, out bool exceedsLimit)) {
                if (exceedsLimit) throw OfficeBoundedStreamReader.EncodedLimitExceeded(options.MaxEncodedBytes);
                throw new InvalidDataException("The image stream is empty, incomplete, or exceeds the memory limit.");
            }
            return bytes;
        } finally {
            if (stream.CanSeek) stream.Position = position;
        }
    }

    internal static async Task<(byte[] Bytes, long Retained)> ReadEncodedAsync(Stream stream, int maxBytes, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The source stream must be readable.", nameof(stream));
        long position = stream.CanSeek ? stream.Position : 0L;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (stream.CanSeek) {
                if (!OfficeBoundedStreamReader.TryPrepareSeekableRead(stream, maxBytes, out byte[] buffer, out long retained, out bool borrowed)) {
                    if (OfficeBoundedStreamReader.IsOverLimit(stream, maxBytes)) throw OfficeBoundedStreamReader.EncodedLimitExceeded(maxBytes);
                    throw new InvalidDataException("The image stream is empty or exceeds the memory limit.");
                }
                if (borrowed) return (buffer, retained);
                int offset = 0;
                while (offset < buffer.Length) {
                    int read = await stream.ReadAsync(buffer, offset, buffer.Length - offset, cancellationToken).ConfigureAwait(false);
                    if (read <= 0) throw new InvalidDataException("The image stream ended before its reported length.");
                    offset += read;
                }
                return (buffer, retained);
            }
            using var collected = new MemoryStream(Math.Min(maxBytes, 64 * 1024));
            var chunk = new byte[16 * 1024];
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int remaining = maxBytes - checked((int)collected.Length);
                int read = await stream.ReadAsync(chunk, 0, Math.Min(chunk.Length, remaining + 1), cancellationToken).ConfigureAwait(false);
                if (read <= 0) break;
                if (!OfficeBoundedStreamReader.TryAppend(collected, chunk, read, maxBytes)) {
                    throw OfficeBoundedStreamReader.EncodedLimitExceeded(maxBytes);
                }
            }
            if (!OfficeBoundedStreamReader.TryFinish(collected, cancellationToken, out byte[] bytes)) {
                throw new InvalidDataException("The image stream is empty or exceeds the memory limit.");
            }
            return (bytes, 0L);
        } finally {
            if (stream.CanSeek) stream.Position = position;
        }
    }

    private static OfficeImageMetadata? ReadMetadata(byte[] bytes, OfficeRasterImage image, OfficeRasterDecodeInfo info,
        OfficeRasterDecodeOptions options, CancellationToken cancellationToken) {
        long pixels = options.RetainedManagedBytes + (long)image.Width * image.Height * 4L;
        OfficeImageMetadata? metadata = info.KeptColorProfile == null ? ReadAllMetadata(bytes, image, info, options, cancellationToken) : null;
        // The pixels have the stored colors, so their profile is needed even where the other metadata is damaged or takes too much memory.
        // The reader of all metadata knows only the first page of a TIFF file.
        if (metadata != null && !(info.Format == OfficeImageFormat.Tiff && options.FrameIndex > 0)) {
            // The gamma and chromaticities of a PNG describe its colors as a profile does.
            if (info.Format == OfficeImageFormat.Png && metadata.IccProfileData == null && !info.UsedCallerCodec)
                metadata.IccProfile = OfficeImageMetadataInspector.ReadPngCalibration(bytes, cancellationToken, out _);
            // Inks are already converted to sRGB, and their profile says nothing about RGB pixels.
            if (OfficeIccPixelConverter.HasColorSpace(metadata.IccProfileData, "CMYK")) metadata.IccProfile = null;
            if (metadata.IccProfileData is { } profile) metadata.IccProfileIsUnrelated = info.UsedCallerCodec || IsUnrelated(profile, bytes, info.Format, options.FrameIndex, cancellationToken);
            return metadata;
        }
        OfficeImageMetadata? color = ReadColorProfile(bytes, info, pixels, options.FrameIndex, cancellationToken);
        if (metadata == null) return color;
        metadata.IccProfile = color?.IccProfileData;
        metadata.IccProfileIsUnrelated = color?.IccProfileIsUnrelated ?? false;
        return metadata;
    }

    /// <summary>Reads the profile that belongs to the stored colors of one frame, as metadata without anything else.</summary>
    internal static OfficeImageMetadata? ReadColorProfile(byte[] bytes, OfficeRasterDecodeInfo info, long retainedBytes, int frameIndex, CancellationToken cancellationToken) {
        byte[]? profile = info.KeptColorProfile;
        info.KeptColorProfile = null;
        if (profile != null) return OfficeImageMetadata.FromColorProfile(profile);
        if (info.UsedCallerCodec || info.CallerCodecFrames?[frameIndex] == true || info.Format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Webp or OfficeImageFormat.Tiff or OfficeImageFormat.JpegXr or OfficeImageFormat.Jpeg2000 or OfficeImageFormat.Gif or OfficeImageFormat.Bmp)) return null;
        try {
            profile = OfficeImageMetadataInspector.ReadColorProfile(bytes, info.Format, OfficeIccPixelConverter.GetMaximumProfileBytes(retainedBytes + bytes.LongLength),
                cancellationToken, out _, frameIndex);
        } catch (Exception ex) when (ex is FormatException or InvalidDataException or NotSupportedException or ArgumentException or OverflowException) {
            return null;
        }
        if (profile == null || OfficeIccPixelConverter.HasColorSpace(profile, "CMYK")) return null;
        OfficeImageMetadata metadata = OfficeImageMetadata.FromColorProfile(profile);
        metadata.IccProfileIsUnrelated = IsUnrelated(profile, bytes, info.Format, frameIndex, cancellationToken);
        return metadata;
    }

    /// <summary>True for an RGB profile in a gray or CMYK file.</summary>
    private static bool IsUnrelated(byte[] profile, byte[] bytes, OfficeImageFormat format, int frameIndex, CancellationToken cancellationToken) =>
        OfficeIccPixelConverter.HasColorSpace(profile, "RGB ") &&
        OfficeRasterImageDecoder.CountComponents(bytes, format, new OfficeRasterDecodeOptions { FrameIndex = frameIndex, CancellationToken = cancellationToken }) != 3;

    private static OfficeImageMetadata? ReadAllMetadata(byte[] bytes, OfficeRasterImage image, OfficeRasterDecodeInfo info,
        OfficeRasterDecodeOptions options, CancellationToken cancellationToken) {
        if (info.Format == OfficeImageFormat.Unknown || !OfficeRasterImageFormats.GetCapabilities(info.Format).CanReadMetadata) return null;
        OfficeImageMetadata metadata;
        try {
            long retained = checked(options.RetainedManagedBytes + (long)image.Width * image.Height * 4L);
            long available = OfficeRasterGuards.MaxDecodedBytes - retained - bytes.LongLength - 64 * 1024L;
            // Keep the decoded pixels when optional profiles and their temporary copies would exceed the budget.
            if (available <= 0) return null;
            if (info.Format != OfficeImageFormat.Png && info.Format != OfficeImageFormat.Tiff &&
                available < bytes.LongLength * 4L) return null;
            metadata = OfficeImageMetadata.ReadIdentified(bytes, info.Format, retained, cancellationToken);
        } catch (Exception ex) when (ex is OfficeLimitExceededException or FormatException or InvalidDataException or NotSupportedException or ArgumentException) {
            // The pixels decoded; metadata the reader cannot parse is left out rather than failing the load.
            return null;
        }
        if (info.OrientationNormalized && metadata.GetExifValue(OfficeExifTag.Orientation) != null) {
            metadata.RemoveExifValue(OfficeExifTag.Orientation);
        }
        return metadata;
    }
}
