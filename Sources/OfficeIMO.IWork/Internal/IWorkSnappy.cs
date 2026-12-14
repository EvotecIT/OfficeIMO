namespace OfficeIMO.IWork.Internal;

internal static partial class IWorkSnappy {
    /// <param name="data">The IWA entry bytes.</param>
    /// <param name="options">The load options.</param>
    /// <param name="remainingTotalBytes">The decompressed bytes still allowed across entries.</param>
    /// <param name="cancellationToken">Cancels decoding.</param>
    /// <param name="totalLimitName">The option that sets <paramref name="remainingTotalBytes"/>; defaults to
    /// <see cref="IWorkLoadOptions.MaxTotalDecompressedIwaBytes"/>.</param>
    /// <param name="totalLimit">The configured value of <paramref name="totalLimitName"/>.</param>
    internal static byte[] DecodeIwa(byte[] data, IWorkLoadOptions options, long remainingTotalBytes,
        CancellationToken cancellationToken = default, string? totalLimitName = null, long? totalLimit = null) {
        totalLimitName ??= nameof(IWorkLoadOptions.MaxTotalDecompressedIwaBytes);
        long configuredTotal = totalLimit ?? options.MaxTotalDecompressedIwaBytes;
        cancellationToken.ThrowIfCancellationRequested();
        if (data.Length > options.MaxIwaBytes) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxIwaBytes", options.MaxIwaBytes, message: $"IWA entry size {data.Length} exceeds the configured limit of {options.MaxIwaBytes} bytes.");
        }
        if (remainingTotalBytes <= 0) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, totalLimitName, configuredTotal, message: $"Combined decompressed IWA data exceeds the configured limit of {configuredTotal} bytes.");
        }

        int maximumOutputBytes = (int)Math.Min(options.MaxDecompressedIwaBytes,
            Math.Min(remainingTotalBytes, int.MaxValue));
        (string outputLimitName, long outputLimit) = maximumOutputBytes == options.MaxDecompressedIwaBytes
            ? (nameof(IWorkLoadOptions.MaxDecompressedIwaBytes), (long)options.MaxDecompressedIwaBytes)
            : (totalLimitName, configuredTotal);

        using var output = new MemoryStream(Math.Min(data.Length, maximumOutputBytes));
        int offset = 0;
        while (offset < data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            if (data.Length - offset < 4) throw new InvalidDataException($"Truncated IWA chunk header at offset {offset}.");
            byte chunkType = data[offset];
            int length = data[offset + 1] | data[offset + 2] << 8 | data[offset + 3] << 16;
            offset += 4;
            if (length < 0 || offset > data.Length - length) throw new InvalidDataException($"Truncated IWA chunk payload at offset {offset}.");
            if (chunkType != 0) throw new InvalidDataException($"Unsupported IWA chunk type 0x{chunkType:X2} at offset {offset - 4}.");

            int remainingEntryBytes = maximumOutputBytes - checked((int)output.Length);
            bool chunkLimited = options.MaxSnappyChunkBytes < remainingEntryBytes;
            byte[] block = DecodeRaw(data, offset, length,
                Math.Min(options.MaxSnappyChunkBytes, remainingEntryBytes),
                chunkLimited ? nameof(IWorkLoadOptions.MaxSnappyChunkBytes) : outputLimitName,
                chunkLimited ? options.MaxSnappyChunkBytes : outputLimit, cancellationToken);
            if (output.Length > maximumOutputBytes - block.Length) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, outputLimitName, outputLimit,
                    message: $"Decompressed IWA data exceeds the applicable entry or source-wide limit of {maximumOutputBytes} bytes.");
            }
            output.Write(block, 0, block.Length);
            offset += length;
        }
        return output.ToArray();
    }

    private static byte[] DecodeRaw(byte[] input, int start, int length, int maximumOutputBytes,
        string limitName, long configuredLimit, CancellationToken cancellationToken) {
        int offset = start;
        int end = start + length;
        ulong declared = ReadVarint(input, ref offset, end);
        if (declared > (ulong)maximumOutputBytes || declared > int.MaxValue) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, limitName, configuredLimit,
                message: $"Snappy block declares {declared} bytes, above the applicable entry or source-wide limit of {maximumOutputBytes}.");
        }

        var output = new byte[(int)declared];
        int written = 0;
        while (offset < end && written < output.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            byte tag = input[offset++];
            int kind = tag & 3;
            if (kind == 0) {
                int literalCode = tag >> 2;
                int literalLength;
                if (literalCode < 60) {
                    literalLength = literalCode + 1;
                } else {
                    int byteCount = literalCode - 59;
                    if (byteCount < 1 || byteCount > 4 || offset > end - byteCount) {
                        throw new InvalidDataException("Invalid Snappy literal length.");
                    }
                    uint encoded = 0;
                    for (int index = 0; index < byteCount; index++) encoded |= (uint)input[offset++] << (index * 8);
                    if (encoded == uint.MaxValue) throw new InvalidDataException("Snappy literal length overflows the supported range.");
                    literalLength = checked((int)encoded + 1);
                }
                EnsureCopyBounds(offset, literalLength, end, written, output.Length, "literal");
                Buffer.BlockCopy(input, offset, output, written, literalLength);
                offset += literalLength;
                written += literalLength;
                continue;
            }

            int copyLength;
            int copyOffset;
            if (kind == 1) {
                if (offset >= end) throw new InvalidDataException("Truncated Snappy copy-1 tag.");
                copyLength = 4 + ((tag >> 2) & 7);
                copyOffset = ((tag & 0xe0) << 3) | input[offset++];
            } else if (kind == 2) {
                if (offset > end - 2) throw new InvalidDataException("Truncated Snappy copy-2 tag.");
                copyLength = 1 + (tag >> 2);
                copyOffset = input[offset] | input[offset + 1] << 8;
                offset += 2;
            } else {
                if (offset > end - 4) throw new InvalidDataException("Truncated Snappy copy-4 tag.");
                copyLength = 1 + (tag >> 2);
                uint rawOffset = IWorkProtobuf.ReadUInt32(input, offset);
                if (rawOffset > int.MaxValue) throw new InvalidDataException("Snappy copy offset exceeds the supported range.");
                copyOffset = (int)rawOffset;
                offset += 4;
            }

            if (copyOffset <= 0 || copyOffset > written || copyLength > output.Length - written) {
                throw new InvalidDataException("Snappy copy references data outside the decoded prefix.");
            }
            for (int index = 0; index < copyLength; index++) output[written + index] = output[written - copyOffset + index];
            written += copyLength;
        }

        if (offset != end || written != output.Length) {
            throw new InvalidDataException($"Snappy block decoded {written} of {output.Length} declared bytes.");
        }
        return output;
    }

    private static ulong ReadVarint(byte[] input, ref int offset, int end) {
        ulong result = 0;
        int shift = 0;
        while (shift < 64) {
            if (offset >= end) throw new InvalidDataException("Truncated Snappy length varint.");
            byte value = input[offset++];
            if (shift == 63 && (value & 0xfe) != 0) throw new InvalidDataException("Snappy length varint overflows UInt64.");
            result |= (ulong)(value & 0x7f) << shift;
            if ((value & 0x80) == 0) return result;
            shift += 7;
        }
        throw new InvalidDataException("Snappy length varint exceeds ten bytes.");
    }

    private static void EnsureCopyBounds(int sourceOffset, int length, int sourceEnd,
        int targetOffset, int targetLength, string operation) {
        if (length < 0 || sourceOffset > sourceEnd - length || targetOffset > targetLength - length) {
            throw new InvalidDataException($"Snappy {operation} exceeds the source or declared output bounds.");
        }
    }
}
