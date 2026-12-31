#if NET8_0_OR_GREATER
using System.Buffers;
#endif
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

internal static partial class OfficeTiffCodec {
    /// <summary>Encodes a single RGBA image directly to a caller-owned writable stream.</summary>
    /// <remarks>The destination remains open after encoding.</remarks>
    public static void EncodeTo(
        OfficeRasterImage image,
        Stream destination,
        OfficeTiffEncodeOptions? options = null) {
        EncodeTo(image, destination, options, CancellationToken.None);
    }

    internal static void EncodeTo(
        OfficeRasterImage image,
        Stream destination,
        OfficeTiffEncodeOptions? options,
        CancellationToken cancellationToken,
        Action<OfficeRasterEncodingCheckpoint>? checkpointObserver = null) {
        ArgumentNullException.ThrowIfNull(image);
        OfficeRasterOutput.EnsureWritable(destination);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeTiffEncodeOptions effective = options ?? new OfficeTiffEncodeOptions();
        ValidateOptions(effective);

        byte[] pixels = image.PixelBuffer;
        int packedLength = 0;
        if (effective.Compression == OfficeTiffCompression.PackBits) {
            packedLength = EncodePackBitsRows(pixels, image.Width * 4, image.Height, output: null, outputOffset: 0, cancellationToken, checkpointObserver);
            if (packedLength > OfficeRasterGuards.MaxEncodedBytes && effective.RequestedCompression == null) effective = WithDeflate(effective);
        }

        // Strips that are compressed before the header is written; the other compressions write their single strip from the pixels.
        byte[][]? strips = null;
        int rowsPerStrip = image.Height;
        if (effective.Compression is OfficeTiffCompression.Lzw or OfficeTiffCompression.Deflate or OfficeTiffCompression.CcittGroup4) {
            rowsPerStrip = GetRowsPerStrip(image, effective);
            strips = EncodeStrips(image, effective, rowsPerStrip, cancellationToken, checkpointObserver);
        }
        int[] stripLengths = strips == null
            ? new[] { effective.Compression == OfficeTiffCompression.None ? pixels.Length : packedLength }
            : Array.ConvertAll(strips, strip => strip.Length);

        byte[] header = CreateEncodingHeader(image, effective, stripLengths, rowsPerStrip);
        long fileLength = header.Length;
        foreach (int length in stripLengths) fileLength += length;
        if (fileLength > int.MaxValue) throw new ArgumentException("The TIFF exceeds the encoded-size limit.");
        AllocateOutput(destination, (int)fileLength);
        cancellationToken.ThrowIfCancellationRequested();
        destination.Write(header, 0, header.Length);
        if (strips != null) {
            for (int index = 0; index < strips.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                destination.Write(strips[index], 0, strips[index].Length);
                strips[index] = Array.Empty<byte>();
            }
        } else if (effective.Compression == OfficeTiffCompression.None) {
            destination.Write(pixels, 0, pixels.Length);
        } else if (WritePackBitsRows(pixels, image.Width * 4, image.Height, destination, cancellationToken) != packedLength) {
            throw new InvalidOperationException("The TIFF PackBits length calculation is inconsistent.");
        }
    }

    private static OfficeTiffEncodeOptions WithDeflate(OfficeTiffEncodeOptions options) => new OfficeTiffEncodeOptions {
        Compression = OfficeTiffCompression.Deflate,
        Predictor = options.Predictor,
        DpiX = options.DpiX,
        DpiY = options.DpiY,
        Resolution = options.Resolution,
        WriteResolution = options.WriteResolution,
        ColorProfile = options.ColorProfile
    };

    // An output in memory gets its final size at once, so it is not copied while it grows.
    private static void AllocateOutput(Stream destination, int length) {
        if (!OfficeRasterOutput.TryGetMemoryStream(destination, out MemoryStream? memory) || !memory!.CanSeek) return;
        if (memory is OfficeImageExportEncodingMemoryStream encoding) encoding.AllocateKnownLength(length);
        else if (memory.Position + length > memory.Capacity) memory.Capacity = checked((int)(memory.Position + length));
    }

    private const int LargePictureStripBytes = 8 * 1024 * 1024;

    // One strip while compressing it stays within the working-memory limit; larger pictures are compressed in parts.
    private static int GetRowsPerStrip(OfficeRasterImage image, OfficeTiffEncodeOptions options) =>
        options.Compression == OfficeTiffCompression.CcittGroup4 ||
        IsSinglePageTiffCompressionWorkingSetWithinLimit(image.PixelBuffer.LongLength, options)
            ? image.Height
            : Math.Max(1, LargePictureStripBytes / (image.Width * 4));

    private static byte[][] EncodeStrips(OfficeRasterImage image, OfficeTiffEncodeOptions options, int rowsPerStrip,
        CancellationToken cancellationToken, Action<OfficeRasterEncodingCheckpoint>? checkpointObserver) {
        byte[] pixels = image.PixelBuffer;
        int rowBytes = image.Width * 4;
        EnsureSinglePageCompressionWorkingSet((long)rowBytes * rowsPerStrip, options);
        if (options.Compression == OfficeTiffCompression.CcittGroup4) {
            return new[] { OfficeFaxEncoder.EncodeGroup4(image, cancellationToken, checkpointObserver) };
        }
        var strips = new byte[(image.Height - 1) / rowsPerStrip + 1][];
        byte[] part = pixels;
        for (int index = 0; index < strips.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            int firstRow = index * rowsPerStrip;
            int rows = Math.Min(rowsPerStrip, image.Height - firstRow);
            if (strips.Length > 1) {
                if (part.Length != rows * rowBytes) part = new byte[rows * rowBytes];
                Buffer.BlockCopy(pixels, firstRow * rowBytes, part, 0, part.Length);
            }
            if (options.Compression == OfficeTiffCompression.Deflate) {
                strips[index] = OfficeZlibCodec.Compress(
                    PrepareTiffCompressionInput(part, image.Width, rows, options, cancellationToken, checkpointObserver), cancellationToken);
            } else {
                using TiffLzwBitWriter lzw = EncodeTiffLzw(part, image.Width, rows, options, cancellationToken, checkpointObserver);
                strips[index] = lzw.ToArray();
            }
        }
        return strips;
    }

#if NET8_0_OR_GREATER
    /// <summary>Encodes a single RGBA image directly to a caller-owned buffer writer.</summary>
    public static void EncodeTo(
        OfficeRasterImage image,
        IBufferWriter<byte> destination,
        OfficeTiffEncodeOptions? options = null) {
        ArgumentNullException.ThrowIfNull(destination);
        using var stream = new OfficeBufferWriterStream(destination);
        EncodeTo(image, stream, options);
    }
#endif

    private static byte[] CreateEncodingHeader(
        OfficeRasterImage image,
        OfficeTiffEncodeOptions options,
        int[] stripLengths,
        int rowsPerStrip) {
        const int ifdOffset = 8;
        int entryCount = GetEncodingEntryCount(options);
        int ifdLength = 2 + (entryCount * 12) + 4;
        int bitsPerSampleOffset = checked(ifdOffset + ifdLength);
        int xResolutionOffset = checked(bitsPerSampleOffset + GetEncodingSampleBytes(options));
        int yResolutionOffset = checked(xResolutionOffset + 8);
        int profileOffset = options.WriteResolution ? checked(yResolutionOffset + 8) : xResolutionOffset;
        // The offsets and lengths of several strips follow the profile.
        int stripTableOffset = checked(profileOffset + GetEncodingProfileBytes(options));
        int stripCount = stripLengths.Length;
        int stripOffset = stripCount == 1 ? stripTableOffset : checked(stripTableOffset + stripCount * 8);
        var output = new byte[stripOffset];

        output[0] = (byte)'I';
        output[1] = (byte)'I';
        WriteUInt16(output, 2, 42);
        WriteUInt32(output, 4, ifdOffset);
        WritePageIfd(output, ifdOffset, image, options,
            stripCount == 1 ? stripOffset : stripTableOffset,
            stripCount == 1 ? stripLengths[0] : stripTableOffset + stripCount * 4,
            bitsPerSampleOffset, xResolutionOffset, yResolutionOffset, nextIfdOffset: 0, profileOffset, stripCount, rowsPerStrip);
        if (stripCount > 1) {
            for (int index = 0; index < stripCount; index++) {
                WriteUInt32(output, stripTableOffset + index * 4, stripOffset);
                WriteUInt32(output, stripTableOffset + (stripCount + index) * 4, stripLengths[index]);
                stripOffset = checked(stripOffset + stripLengths[index]);
            }
        }
        options.ColorProfile?.CopyTo(output, profileOffset);
        return output;
    }

    private static int WritePackBitsRows(
        byte[] input,
        int rowBytes,
        int rowCount,
        Stream destination,
        CancellationToken cancellationToken) {
        if (rowBytes <= 0 || rowCount <= 0 || (long)rowBytes * rowCount != input.Length) {
            throw new ArgumentException("TIFF PackBits row dimensions do not match the input buffer.");
        }
        int written = 0;
        for (int row = 0; row < rowCount; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            written = checked(written + WritePackBits(
                input, row * rowBytes, rowBytes, destination, cancellationToken));
        }
        return written;
    }

    private static int WritePackBits(
        byte[] input,
        int inputOffset,
        int inputCount,
        Stream destination,
        CancellationToken cancellationToken) {
        int index = inputOffset;
        int inputEnd = checked(inputOffset + inputCount);
        int written = 0;
        while (index < inputEnd) {
            if ((index & 0x3FFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            int runLength = CountRun(input, index, inputEnd);
            if (runLength >= 3) {
                destination.WriteByte(unchecked((byte)(257 - runLength)));
                destination.WriteByte(input[index]);
                written = checked(written + 2);
                index += runLength;
                continue;
            }

            int literalStart = index;
            int literalLength = 0;
            while (index < inputEnd && literalLength < 128) {
                runLength = CountRun(input, index, inputEnd);
                if (runLength >= 3) break;
                int take = Math.Min(runLength, 128 - literalLength);
                index += take;
                literalLength += take;
            }

            destination.WriteByte((byte)(literalLength - 1));
            destination.Write(input, literalStart, literalLength);
            written = checked(written + literalLength + 1);
        }
        return written;
    }
}
