using System.IO.Compression;
#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
using System.Runtime.Intrinsics.X86;
#endif

namespace OfficeIMO.Core.Internal {
    /// <summary>Encodes and decodes RFC 1950 zlib streams with checksum validation.</summary>
    internal static class OfficeZlibCodec {
        internal static byte[] Compress(byte[] bytes) {
            return Compress(bytes, CancellationToken.None);
        }

        internal static byte[] Compress(byte[] bytes, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(bytes);
            cancellationToken.ThrowIfCancellationRequested();
            using var output = new MemoryStream();
            output.WriteByte(0x78);
            output.WriteByte(0x9C);
            using (var deflate = new DeflateStream(output,
                       CompressionLevel.Optimal, leaveOpen: true)) {
                const int chunkSize = 64 * 1024;
                for (int offset = 0; offset < bytes.Length; offset += chunkSize) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int count = Math.Min(chunkSize, bytes.Length - offset);
                    deflate.Write(bytes, offset, count);
                }
            }
            uint checksum = Adler32(bytes, cancellationToken);
            output.WriteByte(unchecked((byte)(checksum >> 24)));
            output.WriteByte(unchecked((byte)(checksum >> 16)));
            output.WriteByte(unchecked((byte)(checksum >> 8)));
            output.WriteByte(unchecked((byte)checksum));
            return output.ToArray();
        }

        internal static byte[] Decompress(byte[] bytes, int maximumOutputBytes,
            int? expectedOutputBytes = null,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(bytes);
            ArgumentOutOfRangeException.ThrowIfNegative(maximumOutputBytes);
            if (expectedOutputBytes.HasValue && expectedOutputBytes.Value < 0) {
                throw new ArgumentOutOfRangeException(nameof(expectedOutputBytes));
            }
            if (expectedOutputBytes.HasValue && expectedOutputBytes.Value > maximumOutputBytes) {
                throw new OfficeDecompressionSizeLimitException(
                    $"The decompressed zlib stream exceeds {maximumOutputBytes} bytes.");
            }
            if (bytes.Length < 6) throw new InvalidDataException("The zlib stream is truncated.");

            int compressionMethodAndInfo = bytes[0];
            int flags = bytes[1];
            if ((compressionMethodAndInfo & 0x0F) != 8
                || (compressionMethodAndInfo >> 4) > 7
                || ((compressionMethodAndInfo << 8) + flags) % 31 != 0) {
                throw new InvalidDataException("The zlib stream header is invalid.");
            }
            if ((flags & 0x20) != 0) {
                throw new NotSupportedException("Preset-dictionary zlib streams are not supported.");
            }
            cancellationToken.ThrowIfCancellationRequested();
#if NET8_0_OR_GREATER
            // An exact-size payload inflates once into its final buffer. The managed
            // decoder enforces the same structure, distance, output and trailing-byte
            // rules as validation followed by DeflateStream; any rejection takes the
            // original path below, which reports the specific failure.
            if (expectedOutputBytes.HasValue) {
                var inflated = new byte[expectedOutputBytes.Value];
                if (OfficeDeflateStreamValidator.TryInflateExact(
                        bytes, 2, bytes.Length - 6, inflated, inflated.Length, publish: null, cancellationToken)) {
                    if (Adler32(inflated, cancellationToken) != ReadBigEndianUInt32(bytes, bytes.Length - 4)) {
                        throw new InvalidDataException("The zlib stream Adler-32 checksum is invalid.");
                    }
                    return inflated;
                }
            }
#endif
            int validationOutputLimit = expectedOutputBytes ?? maximumOutputBytes;
            if (!OfficeDeflateStreamValidator.TryValidateExact(
                    bytes, 2, bytes.Length - 6, validationOutputLimit,
                    out bool outputLimitExceeded, cancellationToken)) {
                if (outputLimitExceeded) {
                    if (expectedOutputBytes.HasValue && expectedOutputBytes.Value < maximumOutputBytes) {
                        throw new InvalidDataException(
                            $"The zlib stream expanded beyond the expected {expectedOutputBytes} bytes.");
                    }
                    throw new OfficeDecompressionSizeLimitException(
                        $"The decompressed zlib stream exceeds {maximumOutputBytes} bytes.");
                }
                throw new InvalidDataException("The zlib stream contains an invalid or trailing Deflate payload.");
            }

            using var source = new MemoryStream(bytes, 2, bytes.Length - 6, writable: false);
            using var deflate = new DeflateStream(source, CompressionMode.Decompress);
            byte[] result = expectedOutputBytes.HasValue
                ? DecompressExact(deflate, expectedOutputBytes.Value, maximumOutputBytes, cancellationToken)
                : DecompressBounded(deflate, maximumOutputBytes, cancellationToken);
            uint expectedChecksum = ReadBigEndianUInt32(bytes, bytes.Length - 4);
            if (Adler32(result, cancellationToken) != expectedChecksum) {
                throw new InvalidDataException("The zlib stream Adler-32 checksum is invalid.");
            }
            return result;
        }

        /// <summary>Whether the two bytes before the Deflate data are a valid zlib header without a preset dictionary.</summary>
        internal static bool IsSupportedHeader(int compressionMethodAndInfo, int flags) =>
            (compressionMethodAndInfo & 0x0F) == 8 && compressionMethodAndInfo >> 4 <= 7 &&
            ((compressionMethodAndInfo << 8) + flags) % 31 == 0 && (flags & 0x20) == 0;

#if NET8_0_OR_GREATER
        /// <summary>
        /// Inflates one complete zlib stream into the first <paramref name="outputLength"/> bytes of a caller's buffer.
        /// Returns false, with those bytes undefined, for every stream <see cref="Decompress"/> would reject.
        /// </summary>
        internal static bool TryDecompressExact(byte[] bytes, int offset, int count, byte[] output, int outputLength,
            CancellationToken cancellationToken = default) {
            if (count < 6 || offset < 0 || offset > bytes.Length - count) return false;
            int compressionMethodAndInfo = bytes[offset];
            int flags = bytes[offset + 1];
            return IsSupportedHeader(compressionMethodAndInfo, flags) &&
                OfficeDeflateStreamValidator.TryInflateExact(
                    bytes, offset + 2, count - 6, output, outputLength, publish: null, cancellationToken) &&
                Adler32(output, outputLength, cancellationToken) == ReadBigEndianUInt32(bytes, offset + count - 4);
        }
#endif

        /// <summary>Validates one exact zlib payload with a fixed-size decode buffer.</summary>
        internal static bool TryValidateExact(
            byte[] bytes,
            int offset,
            int count,
            int expectedOutputBytes,
            CancellationToken cancellationToken = default) {
            if (bytes == null || offset < 0 || count < 6 || expectedOutputBytes < 0 ||
                offset > bytes.Length - count) return false;
            int compressionMethodAndInfo = bytes[offset];
            int flags = bytes[offset + 1];
            if ((compressionMethodAndInfo & 0x0F) != 8 ||
                (compressionMethodAndInfo >> 4) > 7 ||
                ((compressionMethodAndInfo << 8) + flags) % 31 != 0 ||
                (flags & 0x20) != 0 ||
                !OfficeDeflateStreamValidator.TryValidateExact(
                    bytes, offset + 2, count - 6, expectedOutputBytes, cancellationToken)) return false;

            uint adler = OfficeAdler32.Begin();
            int total = 0;
            byte[] buffer = new byte[8192];
            try {
                using var source = new MemoryStream(bytes, offset + 2, count - 6, writable: false);
                using var deflate = new DeflateStream(source, CompressionMode.Decompress);
                int read;
                while ((read = deflate.Read(buffer, 0, buffer.Length)) != 0) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (read > expectedOutputBytes - total) return false;
                    total += read;
                    adler = OfficeAdler32.Append(adler, buffer, 0, read);
                }
            } catch (InvalidDataException) {
                return false;
            }
            return total == expectedOutputBytes &&
                adler == ReadBigEndianUInt32(bytes, offset + count - 4);
        }

        internal static uint Adler32(byte[] data, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(data);
            return Adler32(data, data.Length, cancellationToken);
        }

        private static uint Adler32(byte[] data, int count, CancellationToken cancellationToken) {
            const int Chunk = 1024 * 1024;
            uint adler = OfficeAdler32.Begin();
            for (int offset = 0; offset < count; offset += Chunk) {
                cancellationToken.ThrowIfCancellationRequested();
                adler = OfficeAdler32.Append(adler, data, offset, Math.Min(Chunk, count - offset));
            }
            return adler;
        }

        private static byte[] DecompressExact(
            DeflateStream deflate,
            int expectedOutputBytes,
            int maximumOutputBytes,
            CancellationToken cancellationToken) {
            ArgumentOutOfRangeException.ThrowIfNegative(expectedOutputBytes);
            if (expectedOutputBytes > maximumOutputBytes) {
                throw new OfficeDecompressionSizeLimitException(
                    $"The decompressed zlib stream exceeds {maximumOutputBytes} bytes.");
            }

            var result = new byte[expectedOutputBytes];
            int offset = 0;
            while (offset < result.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = deflate.Read(result, offset, result.Length - offset);
                if (read == 0) {
                    throw new InvalidDataException(
                        $"The zlib stream expanded to {offset} bytes instead of {expectedOutputBytes} bytes.");
                }
                offset += read;
            }
            if (deflate.ReadByte() != -1) {
                throw new InvalidDataException(
                    $"The zlib stream expanded beyond the expected {expectedOutputBytes} bytes.");
            }
            return result;
        }

        private static byte[] DecompressBounded(
            DeflateStream deflate,
            int maximumOutputBytes,
            CancellationToken cancellationToken) {
            using var output = new MemoryStream();
            var buffer = new byte[8192];
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = deflate.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                if (output.Length > maximumOutputBytes - read) {
                    throw new OfficeDecompressionSizeLimitException(
                        $"The decompressed zlib stream exceeds {maximumOutputBytes} bytes.");
                }
                output.Write(buffer, 0, read);
            }
            return output.ToArray();
        }

        private static uint ReadBigEndianUInt32(byte[] bytes, int offset) =>
            unchecked(((uint)bytes[offset] << 24)
                | ((uint)bytes[offset + 1] << 16)
                | ((uint)bytes[offset + 2] << 8)
                | bytes[offset + 3]);
    }
}
