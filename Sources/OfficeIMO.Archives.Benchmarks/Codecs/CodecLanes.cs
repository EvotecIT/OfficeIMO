using System.Text;
using System.Buffers;
using System.IO.Compression;
using ICSharpCode.SharpZipLib.BZip2;
using K4os.Compression.LZ4;
using K4os.Compression.LZ4.Streams;
using MzBZip2Stream = Meziantou.Framework.Compression.BZip2Stream;
using MzBZip2Options = Meziantou.Framework.Compression.BZip2CompressionOptions;
using MzXzOptions = Meziantou.Framework.Compression.XzCompressionOptions;
using MzXzStream = Meziantou.Framework.Compression.XzStream;
using OneBZip2 = RecursiveAI.OneCompress.BZip2;
using OneDeflate = RecursiveAI.OneCompress.Deflate;
using OneLz4 = RecursiveAI.OneCompress.Lz4;
using OneXz = RecursiveAI.OneCompress.Xz;
using OneZstd = RecursiveAI.OneCompress.Zstd;
using ScBZip2Stream = SharpCompress.Compressors.BZip2.BZip2Stream;
using ScCompressionMode = SharpCompress.Compressors.CompressionMode;
using ScGZipStream = SharpCompress.Compressors.Deflate.GZipStream;
using ScLevel = SharpCompress.Compressors.Deflate.CompressionLevel;
using ScXzStream = SharpCompress.Compressors.Xz.XZStream;
using SzlGZipInput = ICSharpCode.SharpZipLib.GZip.GZipInputStream;
using SzlGZipOutput = ICSharpCode.SharpZipLib.GZip.GZipOutputStream;

namespace OfficeIMO.Archives.Benchmarks.Codecs;

/// <summary>One library's encoder for a codec at one of its levels.</summary>
internal sealed record EncodeLane(string Codec, string Library, string Level, Func<byte[], byte[]> Encode);

/// <summary>One library's decoder for a codec. The expected length lets a block decoder size its output.</summary>
internal sealed record DecodeLane(string Codec, string Library, Func<byte[], int, byte[]> Decode);

/// <summary>
/// The encoders and decoders compared for each single-stream codec. OfficeIMO's encoders run at each of their five levels;
/// every other library is run at its default level and, where it has them, its fastest and best levels. Zstandard's best is level 19, the highest level without the long-window "ultra" mode.
/// </summary>
internal static class CodecLanes {
    internal static readonly string[] Codecs = { "gzip", "zstd", "xz", "lz4", "bzip2" };

    /// <summary>Libraries that call native code for a codec, so readers know which rows compare managed against native.</summary>
    internal static readonly IReadOnlyDictionary<string, string> NativeLibraries = new Dictionary<string, string>(StringComparer.Ordinal) {
        ["System.IO.Compression"] = "native zlib-ng in the .NET runtime"
    };

    private static ArchiveDecompressionOptions OfficeReadOptions(ArchiveCompression method) => new() {
        Method = method,
        MaxInputBytes = 512L * 1024 * 1024,
        MaxExpandedBytes = 512L * 1024 * 1024
    };

    internal static IReadOnlyList<EncodeLane> Encoders() => OfficeimoEncoders().Concat(new EncodeLane[] {
        new("gzip", "System.IO.Compression", "default", static data => SioGzip(data, CompressionLevel.Optimal)),
        new("gzip", "System.IO.Compression", "fastest", static data => SioGzip(data, CompressionLevel.Fastest)),
        new("gzip", "System.IO.Compression", "best", static data => SioGzip(data, CompressionLevel.SmallestSize)),
        new("gzip", "SharpCompress", "default", static data => ScGzip(data, ScLevel.Default)),
        new("gzip", "SharpCompress", "fastest", static data => ScGzip(data, ScLevel.BestSpeed)),
        new("gzip", "SharpCompress", "best", static data => ScGzip(data, ScLevel.BestCompression)),
        new("gzip", "SharpZipLib", "default", static data => SzlGzip(data, 6)),
        new("gzip", "SharpZipLib", "fastest", static data => SzlGzip(data, 1)),
        new("gzip", "SharpZipLib", "best", static data => SzlGzip(data, 9)),
        new("gzip", "OneCompress", "default", static data => OneDeflate.GZip.Compress(data, new OneDeflate.DeflateOptions())),
        new("gzip", "OneCompress", "fastest", static data => OneDeflate.GZip.Compress(data, new OneDeflate.DeflateOptions { Level = 1 })),
        new("gzip", "OneCompress", "best", static data => OneDeflate.GZip.Compress(data, new OneDeflate.DeflateOptions { Level = 9 })),

        new("zstd", "ZstdSharp", "default", static data => ZstdSharpEncode(data, 3)),
        new("zstd", "ZstdSharp", "fastest", static data => ZstdSharpEncode(data, 1)),
        new("zstd", "ZstdSharp", "best", static data => ZstdSharpEncode(data, 19)),
        new("zstd", "OneCompress", "default", static data => OneZstd.Zstd.Compress(data, new OneZstd.ZstdCompressionOptions())),
        new("zstd", "OneCompress", "fastest", static data => OneZstd.Zstd.Compress(data, new OneZstd.ZstdCompressionOptions { Level = 1 })),
        new("zstd", "OneCompress", "best", static data => OneZstd.Zstd.Compress(data, new OneZstd.ZstdCompressionOptions { Level = 19 })),

        new("xz", "OneCompress", "default", static data => OneXz.Xz.Compress(data, new OneXz.XzCompressionOptions())),
        new("xz", "OneCompress", "fastest", static data => OneXz.Xz.Compress(data, new OneXz.XzCompressionOptions { Lzma = new() { Preset = 0 } })),
        new("xz", "OneCompress", "best", static data => OneXz.Xz.Compress(data, new OneXz.XzCompressionOptions { Lzma = new() { Preset = 9 } })),
        new("xz", "Meziantou", "default", static data => MzXz(data, new MzXzOptions())),
        new("xz", "Meziantou", "fastest", static data => MzXz(data, new MzXzOptions { Preset = 0 })),
        new("xz", "Meziantou", "best", static data => MzXz(data, new MzXzOptions { Preset = 9 })),

        new("lz4", "K4os.Compression.LZ4", "default", static data => K4osEncode(data, LZ4Level.L00_FAST)),
        new("lz4", "K4os.Compression.LZ4", "high", static data => K4osEncode(data, LZ4Level.L09_HC)),
        new("lz4", "K4os.Compression.LZ4", "best", static data => K4osEncode(data, LZ4Level.L12_MAX)),
        new("lz4", "OneCompress", "default", static data => OneLz4.Lz4.Compress(data, new OneLz4.Lz4CompressionOptions())),
        new("lz4", "OneCompress", "best", static data => OneLz4.Lz4.Compress(data, new OneLz4.Lz4CompressionOptions { Level = 12 })),

        new("bzip2", "SharpCompress", "default", static data => ScBzip2(data)),
        new("bzip2", "SharpZipLib", "default", static data => SzlBzip2(data, 9)),
        new("bzip2", "SharpZipLib", "fastest", static data => SzlBzip2(data, 1)),
        new("bzip2", "OneCompress", "default", static data => OneBZip2.BZip2.Compress(data, new OneBZip2.BZip2Options())),
        new("bzip2", "OneCompress", "fastest", static data => OneBZip2.BZip2.Compress(data, new OneBZip2.BZip2Options { Level = 1 })),
        new("bzip2", "Meziantou", "default", static data => MzBzip2(data, new MzBZip2Options())),
        new("bzip2", "Meziantou", "fastest", static data => MzBzip2(data, new MzBZip2Options { BlockSize = 1 }))
    }).ToArray();

    private static readonly ArchiveCompressionLevel[] OfficeimoLevels = {
        ArchiveCompressionLevel.Fastest, ArchiveCompressionLevel.Fast, ArchiveCompressionLevel.Default,
        ArchiveCompressionLevel.Best, ArchiveCompressionLevel.Smallest
    };

    private const int PartBytes = 1024 * 1024;

    private static IEnumerable<EncodeLane> OfficeimoEncoders() {
        foreach (ArchiveCompressionLevel level in OfficeimoLevels) {
            string name = level.ToString().ToLowerInvariant();
            yield return new("gzip", "OfficeIMO", name, data => Officeimo(data, (s, d) => ArchiveCodec.Compress(s, d, ArchiveCompression.GZip, new ArchiveCompressionOptions { CompressionLevel = level })));
            yield return new("zstd", "OfficeIMO", name, data => Officeimo(data, (s, d) => ArchiveCodec.Compress(s, d, ArchiveCompression.Zstandard, new ArchiveCompressionOptions { CompressionLevel = level })));
            yield return new("xz", "OfficeIMO", name, data => Officeimo(data, (s, d) => ArchiveCodec.Compress(s, d, ArchiveCompression.Xz, new ArchiveCompressionOptions { CompressionLevel = level })));
            yield return new("lz4", "OfficeIMO", name, data => Officeimo(data, (s, d) => ArchiveCodec.Compress(s, d, ArchiveCompression.Lz4, new ArchiveCompressionOptions { CompressionLevel = level })));
            yield return new("bzip2", "OfficeIMO", name, data => Officeimo(data, (s, d) => ArchiveCodec.Compress(s, d, ArchiveCompression.BZip2, new ArchiveCompressionOptions { CompressionLevel = level })));
        }
        // xz and Zstandard in 1 MiB parts, on one thread and on every core, at the two levels most callers pick.
        int cores = Environment.ProcessorCount;
        foreach (ArchiveCompressionLevel level in new[] { ArchiveCompressionLevel.Fastest, ArchiveCompressionLevel.Default }) {
            foreach (int threads in new[] { 1, cores }) {
                string name = level.ToString().ToLowerInvariant() + " 1MiB parts x" + threads.ToString(System.Globalization.CultureInfo.InvariantCulture);
                var options = new ArchiveCompressionOptions { CompressionLevel = level, PartSize = PartBytes, MaxDegreeOfParallelism = threads };
                yield return new("zstd", "OfficeIMO", name, data => Officeimo(data, (s, d) => ArchiveCodec.Compress(s, d, ArchiveCompression.Zstandard, options)));
                yield return new("xz", "OfficeIMO", name, data => Officeimo(data, (s, d) => ArchiveCodec.Compress(s, d, ArchiveCompression.Xz, options)));
            }
        }
    }

    internal static IReadOnlyList<DecodeLane> Decoders() => new DecodeLane[] {
        new("gzip", "OfficeIMO", static (data, length) => Officeimo(data, length, static (s, d) => ArchiveCodec.Decompress(s, d, OfficeReadOptions(ArchiveCompression.GZip)))),
        new("gzip", "System.IO.Compression", static (data, length) => ReadAll(new GZipStream(new MemoryStream(data), CompressionMode.Decompress), length)),
        new("gzip", "SharpCompress + CRC-32", static (data, length) => ReadAll(ScGzipDecode(data), length)),
        new("gzip", "SharpZipLib", static (data, length) => ReadAll(new SzlGZipInput(new MemoryStream(data)), length)),
        new("gzip", "OneCompress", static (data, _) => OneDeflate.GZip.Decompress(data, new OneDeflate.DeflateDecompressionOptions { MaxOutputSize = long.MaxValue })),

        new("zstd", "OfficeIMO", static (data, length) => Officeimo(data, length, static (s, d) => ArchiveCodec.Decompress(s, d, OfficeReadOptions(ArchiveCompression.Zstandard)))),
        new("zstd", "ZstdSharp", static (data, length) => ZstdSharpDecode(data, length)),
        new("zstd", "OneCompress", static (data, _) => OneZstd.Zstd.Decompress(data, new OneZstd.ZstdDecompressionOptions { MaxOutputSize = long.MaxValue })),

        new("xz", "OfficeIMO", static (data, length) => Officeimo(data, length, static (s, d) => ArchiveCodec.Decompress(s, d, OfficeReadOptions(ArchiveCompression.Xz)))),
        new("xz", "SharpCompress", static (data, length) => ReadAll(new ScXzStream(new MemoryStream(data)), length)),
        new("xz", "OneCompress", static (data, _) => OneXz.Xz.Decompress(data, new OneXz.XzDecompressionOptions { MaxOutputSize = long.MaxValue })),
        new("xz", "Meziantou", static (data, length) => ReadAll(new MzXzStream(new MemoryStream(data), CompressionMode.Decompress, leaveOpen: false), length)),

        new("lz4", "OfficeIMO", static (data, length) => Officeimo(data, length, static (s, d) => ArchiveCodec.Decompress(s, d, OfficeReadOptions(ArchiveCompression.Lz4)))),
        new("lz4", "K4os.Compression.LZ4", static (data, length) => {
            var writer = new ArrayBufferWriter<byte>(length);
            LZ4Frame.Decode(data.AsSpan(), writer, 0);
            return writer.WrittenSpan.ToArray();
        }),
        new("lz4", "OneCompress", static (data, _) => OneLz4.Lz4.Decompress(data, new OneLz4.Lz4DecompressionOptions { MaxOutputSize = long.MaxValue })),

        new("bzip2", "OfficeIMO", static (data, length) => Officeimo(data, length, static (s, d) => ArchiveCodec.Decompress(s, d, OfficeReadOptions(ArchiveCompression.BZip2)))),
        new("bzip2", "SharpCompress", static (data, length) => ReadAll(ScBZip2Stream.Create(new MemoryStream(data), ScCompressionMode.Decompress, false), length)),
        new("bzip2", "SharpZipLib", static (data, length) => ReadAll(new BZip2InputStream(new MemoryStream(data)), length)),
        new("bzip2", "OneCompress", static (data, _) => OneBZip2.BZip2.Decompress(data, new OneBZip2.BZip2DecompressionOptions { MaxOutputSize = long.MaxValue })),
        new("bzip2", "Meziantou", static (data, length) => ReadAll(new MzBZip2Stream(new MemoryStream(data), CompressionMode.Decompress, leaveOpen: false), length))
    };

    /// <summary>
    /// The encoder whose default output every decoder of a codec reads in the decompression lanes, so all decoders see
    /// the same bytes: the codec's most widely used managed encoder at its default level.
    /// </summary>
    internal static string ReferenceEncoder(string codec) => codec switch {
        "gzip" => "System.IO.Compression",
        "zstd" => "ZstdSharp",
        "xz" => "OneCompress",
        "lz4" => "K4os.Compression.LZ4",
        "bzip2" => "SharpZipLib",
        _ => throw new ArgumentOutOfRangeException(nameof(codec))
    };

    private static byte[] Officeimo(byte[] data, Action<Stream, Stream> compress) {
        using var output = new MemoryStream(data.Length / 2 + 64);
        compress(new MemoryStream(data, writable: false), output);
        return output.ToArray();
    }

    private static byte[] Officeimo<T>(byte[] data, int length, Func<Stream, Stream, T> decompress) {
        var output = new MemoryStream(length);
        decompress(new MemoryStream(data, writable: false), output);
        return output.Length == output.Capacity ? output.GetBuffer() : output.ToArray();
    }

    /// <summary>SharpCompress reads gzip without comparing the content with the recorded CRC-32, which the other libraries do.</summary>
    internal static Stream ScGzipDecode(byte[] data) => new CheckedStream(
        new ScGZipStream(new MemoryStream(data, writable: false), ScCompressionMode.Decompress),
        System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(data.Length - 8)));

    /// <summary>Compares the CRC-32 of everything that was read once the end is reached.</summary>
    private sealed class CheckedStream(Stream inner, uint expected) : Stream {
        private readonly System.IO.Hashing.Crc32 _crc = new();

        public override int Read(byte[] buffer, int offset, int count) {
            int read = inner.Read(buffer, offset, count);
            if (read > 0) _crc.Append(buffer.AsSpan(offset, read));
            else if (count > 0 && _crc.GetCurrentHashAsUInt32() != expected) throw new InvalidDataException("The gzip content does not match its CRC-32.");
            return read;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) inner.Dispose();
            base.Dispose(disposing);
        }
    }

    private static byte[] ReadAll(Stream stream, int length) {
        using (stream) {
            var output = new byte[length];
            int read = 0;
            while (read < length) {
                int count = stream.Read(output, read, length - read);
                if (count == 0) break;
                read += count;
            }
            if (read != length || stream.ReadByte() != -1) throw new InvalidDataException($"Decoded {read} bytes, expected {length}.");
            return output;
        }
    }

    private static byte[] SioGzip(byte[] data, CompressionLevel level) {
        using var output = new MemoryStream(data.Length / 2 + 64);
        using (var gzip = new GZipStream(output, level, leaveOpen: true)) gzip.Write(data);
        return output.ToArray();
    }

    private static byte[] ScGzip(byte[] data, ScLevel level) {
        using var output = new MemoryStream(data.Length / 2 + 64);
        using (var gzip = new ScGZipStream(output, ScCompressionMode.Compress, level, Encoding.UTF8)) gzip.Write(data, 0, data.Length);
        return output.ToArray();
    }

    private static byte[] SzlGzip(byte[] data, int level) {
        using var output = new MemoryStream(data.Length / 2 + 64);
        using (var gzip = new SzlGZipOutput(output) { IsStreamOwner = false }) {
            gzip.SetLevel(level);
            gzip.Write(data, 0, data.Length);
        }
        return output.ToArray();
    }

    private static byte[] ScBzip2(byte[] data) {
        using var output = new MemoryStream(data.Length / 2 + 64);
        using (var bzip2 = ScBZip2Stream.Create(output, ScCompressionMode.Compress, false)) bzip2.Write(data, 0, data.Length);
        return output.ToArray();
    }

    private static byte[] SzlBzip2(byte[] data, int blockSize) {
        using var output = new MemoryStream(data.Length / 2 + 64);
        using (var bzip2 = new BZip2OutputStream(output, blockSize) { IsStreamOwner = false }) bzip2.Write(data, 0, data.Length);
        return output.ToArray();
    }

    private static byte[] MzXz(byte[] data, MzXzOptions options) {
        using var output = new MemoryStream(data.Length / 2 + 64);
        using (var xz = new MzXzStream(output, options, leaveOpen: true)) xz.Write(data);
        return output.ToArray();
    }

    private static byte[] MzBzip2(byte[] data, MzBZip2Options options) {
        using var output = new MemoryStream(data.Length / 2 + 64);
        using (var bzip2 = new MzBZip2Stream(output, options, leaveOpen: true)) bzip2.Write(data);
        return output.ToArray();
    }

    private static byte[] ZstdSharpEncode(byte[] data, int level) {
        using var compressor = new ZstdSharp.Compressor(level);
        return compressor.Wrap(data).ToArray();
    }

    private static byte[] ZstdSharpDecode(byte[] data, int length) {
        using var decompressor = new ZstdSharp.Decompressor();
        var output = new byte[length];
        int written = decompressor.Unwrap(data, output);
        if (written != length) throw new InvalidDataException($"Decoded {written} bytes, expected {length}.");
        return output;
    }

    private static byte[] K4osEncode(byte[] data, LZ4Level level) {
        var writer = new ArrayBufferWriter<byte>(data.Length / 2 + 64);
        LZ4Frame.Encode(data.AsSpan(), writer, level, 0);
        return writer.WrittenSpan.ToArray();
    }
}
