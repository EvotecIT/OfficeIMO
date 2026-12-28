using System.IO.Compression;
using System.Security.Cryptography;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Archives.Benchmarks.Codecs;
using OneBrotli = RecursiveAI.OneCompress.Brotli;
using OneZstd = RecursiveAI.OneCompress.Zstd;

namespace OfficeIMO.Archives.Benchmarks.Comparisons;

/// <summary>One library's way to compress a block of memory to a complete stream.</summary>
internal sealed record CompressLane(string Codec, string Library, Func<byte[], byte[]> Compress);

/// <summary>One library's way to decompress a complete stream of a known length into memory.</summary>
internal sealed record DecompressLane(string Codec, string Library, Func<byte[], int, byte[]> Decompress);

/// <summary>
/// The codecs and inputs of the published comparisons. gzip, bzip2 and xz use the default lanes of the <c>codecs</c>
/// command. Zstandard frames carry a checksum, as the zstd tool writes them and OfficeIMO does, and Brotli is added.
/// </summary>
internal static class CompressionComparison {
    internal const string GZip = "GZip";
    internal const string Zstandard = "Zstandard";
    internal const string BZip2 = "BZip2";
    internal const string Xz = "Xz";
    internal const string Brotli = "Brotli";
    internal const string Text = "Text";
    internal const string Json = "Json";

    // A stream that is this much larger than the smallest one was made with less effort.
    private const double LargestSizeRatio = 1.1;
    private const int ZstandardLevel = 3;
    private const int BrotliQuality = 4;

    private static readonly CompressLane[] Compressors = CodecLanes.Encoders()
        .Where(static lane => lane.Level == "default" && Codec(lane.Codec) is GZip or BZip2 or Xz || lane is { Codec: "zstd", Library: "OfficeIMO", Level: "default" })
        .Select(static lane => new CompressLane(Codec(lane.Codec)!, ArchiveComparison.Library(lane.Library), lane.Encode))
        .Concat([
            new(Zstandard, "ZstdSharp", static data => {
                using var compressor = new ZstdSharp.Compressor(ZstandardLevel);
                compressor.SetParameter(ZstdSharp.Unsafe.ZSTD_cParameter.ZSTD_c_checksumFlag, 1);
                return compressor.Wrap(data).ToArray();
            }),
            new(Zstandard, "OneCompress", static data => OneZstd.Zstd.Compress(data, new OneZstd.ZstdCompressionOptions { Level = ZstandardLevel, Checksum = true })),
            new(Brotli, "OfficeIMO", static data => {
                using var output = new MemoryStream(data.Length / 2);
                ArchiveCodec.Compress(new MemoryStream(data, writable: false), output, ArchiveCompression.Brotli);
                return output.ToArray();
            }),
            new(Brotli, "System.IO.Compression", static data => {
                using var output = new MemoryStream(data.Length / 2);
                using (var brotli = new BrotliStream(output, new BrotliCompressionOptions { Quality = BrotliQuality }, leaveOpen: true)) brotli.Write(data);
                return output.ToArray();
            }),
            new(Brotli, "OneCompress", static data => OneBrotli.Brotli.Compress(data, new OneBrotli.BrotliOptions { Quality = BrotliQuality }))
        ]).ToArray();

    private static readonly DecompressLane[] Decompressors = CodecLanes.Decoders()
        .Where(static lane => Codec(lane.Codec) != null)
        .Select(static lane => new DecompressLane(Codec(lane.Codec)!, ArchiveComparison.Library(lane.Library), lane.Decode))
        .Concat([
            new(Brotli, "OfficeIMO", static (data, length) => {
                var output = new MemoryStream(length);
                ArchiveCodec.Decompress(new MemoryStream(data, writable: false), output, new ArchiveDecompressionOptions { Method = ArchiveCompression.Brotli });
                return output.Length == output.Capacity ? output.GetBuffer() : output.ToArray();
            }),
            new(Brotli, "System.IO.Compression", static (data, length) => {
                using var brotli = new BrotliStream(new MemoryStream(data, writable: false), CompressionMode.Decompress);
                var output = new byte[length];
                brotli.ReadExactly(output);
                return brotli.ReadByte() < 0 ? output : throw new InvalidDataException("The stream is longer than expected.");
            }),
            new(Brotli, "OneCompress", static (data, _) => OneBrotli.Brotli.Decompress(data, new OneBrotli.BrotliDecompressionOptions()))
        ]).ToArray();

    internal static bool CanCompress(string library, string codec) => Compressors.Any(lane => lane.Codec == codec && lane.Library == library);

    internal static bool CanDecompress(string library, string codec) => Decompressors.Any(lane => lane.Codec == codec && lane.Library == library);

    internal static CompressLane[] CompressorsOf(string codec) => Compressors.Where(lane => lane.Codec == codec).ToArray();

    internal static DecompressLane[] DecompressorsOf(string codec) => Decompressors.Where(lane => lane.Codec == codec).ToArray();

    internal static byte[] Input(string content) => content switch {
        Text => CodecCorpus.Text(CodecCorpus.MediumBytes, 1),
        Json => CodecCorpus.Json(CodecCorpus.MediumBytes, 2),
        _ => throw new ArgumentOutOfRangeException(nameof(content), content, "Unknown compression input.")
    };

    /// <summary>The stream all decompressors get, which another library than OfficeIMO writes.</summary>
    internal static byte[] CompressReference(string codec, byte[] data) {
        string library = codec switch {
            GZip or Brotli => "System.IO.Compression",
            Zstandard => "ZstdSharp",
            BZip2 => "SharpZipLib",
            _ => "OneCompress"
        };
        return CompressorsOf(codec).Single(lane => lane.Library == library).Compress(data);
    }

    /// <summary>A stream with one wrong checksum or byte, or null for Brotli, which has no checksum.</summary>
    internal static byte[]? CreateDamaged(string codec) {
        if (codec == Brotli) return null;
        byte[] content = CodecCorpus.Random(256 * 1024, 7), compressed = CompressReference(codec, content);
        if (codec != BZip2) return ComparisonValidation.DamageStoredContent(compressed, content);
        // bzip2 never stores content as it is; the CRC-32 of the first block follows the 4-byte header and the 6-byte block mark.
        compressed[10] ^= 1;
        return compressed;
    }

    internal static string RequireContent(DecompressLane lane, byte[] compressed, byte[] data) {
        ComparisonValidation.Require(lane.Decompress(compressed, data.Length).AsSpan().SequenceEqual(data), $"{lane.Library} decompressed {lane.Codec} to other bytes.");
        return $"{data.Length} bytes, SHA-256 {Convert.ToHexString(SHA256.HashData(data))}";
    }

    internal static void RequireComparableSizes(IReadOnlyCollection<(string Library, int Length)> streams) {
        int smallest = streams.Min(static item => item.Length);
        foreach ((string library, int length) in streams) {
            ComparisonValidation.Require(length <= smallest * LargestSizeRatio, $"{library} wrote {length} bytes where another library needs {smallest}.");
        }
    }

    private static string? Codec(string lane) => lane switch {
        "gzip" => GZip,
        "zstd" => Zstandard,
        "bzip2" => BZip2,
        "xz" => Xz,
        _ => null
    };
}

internal sealed class DecompressCells() : ComparisonCellsConfig(nameof(DecompressBenchmarks.Codec), CompressionComparison.CanDecompress);

internal sealed class CompressCells() : ComparisonCellsConfig(nameof(CompressBenchmarks.Codec), CompressionComparison.CanCompress);

/// <summary>
/// Compares decompressing one stream of 4 MiB in memory with its checksum verified. No allocation column, because
/// System.IO.Compression decompresses in native code.
/// </summary>
[Config(typeof(DecompressCells))]
public class DecompressBenchmarks {
    private byte[] _compressed = [];
    private int _length;
    private Dictionary<string, Func<byte[], int, byte[]>> _lanes = [];

    [Params(CompressionComparison.GZip, CompressionComparison.Zstandard, CompressionComparison.BZip2, CompressionComparison.Xz, CompressionComparison.Brotli)]
    public string Codec { get; set; } = string.Empty;

    [Params(CompressionComparison.Text, CompressionComparison.Json)]
    public string Content { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        byte[] data = CompressionComparison.Input(Content);
        _length = data.Length;
        _compressed = CompressionComparison.CompressReference(Codec, data);
        byte[]? damaged = CompressionComparison.CreateDamaged(Codec);
        foreach (DecompressLane lane in CompressionComparison.DecompressorsOf(Codec)) {
            ComparisonValidation.Record(lane.Library, $"Codec={Codec}; Content={Content}", () => {
                string detail = CompressionComparison.RequireContent(lane, _compressed, data);
                if (damaged == null) return detail;
                ComparisonValidation.RequireRejected(() => lane.Decompress(damaged, 256 * 1024), $"{lane.Library}: a {Codec} stream");
                return detail + "; a wrong checksum is rejected";
            });
            _lanes.Add(lane.Library, lane.Decompress);
        }
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public byte[] OfficeIMO() => _lanes["OfficeIMO"](_compressed, _length);

    [Benchmark]
    [BenchmarkCategory("library:System.IO.Compression", "case:Default")]
    public byte[] SystemIOCompression() => _lanes["System.IO.Compression"](_compressed, _length);

    [Benchmark]
    [BenchmarkCategory("library:SharpCompress", "case:Default")]
    public byte[] SharpCompress() => _lanes["SharpCompress"](_compressed, _length);

    [Benchmark]
    [BenchmarkCategory("library:SharpZipLib", "case:Default")]
    public byte[] SharpZipLib() => _lanes["SharpZipLib"](_compressed, _length);

    [Benchmark]
    [BenchmarkCategory("library:ZstdSharp", "case:Default")]
    public byte[] ZstdSharp() => _lanes["ZstdSharp"](_compressed, _length);

    [Benchmark]
    [BenchmarkCategory("library:OneCompress", "case:Default")]
    public byte[] OneCompress() => _lanes["OneCompress"](_compressed, _length);

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Compression", "case:Default")]
    public byte[] Meziantou() => _lanes["Meziantou.Framework.Compression"](_compressed, _length);
}

/// <summary>Compares compressing 4 MiB in memory at each format's usual level. All outputs must be about as small.</summary>
[Config(typeof(CompressCells))]
public class CompressBenchmarks {
    private byte[] _data = [];
    private Dictionary<string, Func<byte[], byte[]>> _lanes = [];

    [Params(CompressionComparison.GZip, CompressionComparison.Zstandard, CompressionComparison.BZip2, CompressionComparison.Xz, CompressionComparison.Brotli)]
    public string Codec { get; set; } = string.Empty;

    [Params(CompressionComparison.Text, CompressionComparison.Json)]
    public string Content { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        _data = CompressionComparison.Input(Content);
        var streams = new List<(string Library, int Length)>();
        foreach (CompressLane lane in CompressionComparison.CompressorsOf(Codec)) {
            ComparisonValidation.Record(lane.Library, $"Codec={Codec}; Content={Content}", () => {
                byte[] compressed = lane.Compress(_data);
                streams.Add((lane.Library, compressed.Length));
                ComparisonValidation.Require(Codec != CompressionComparison.Zstandard || ArchiveLanes.HasZstandardChecksum(compressed), $"{lane.Library} wrote no checksum.");
                // Every other library must read the same bytes back, so no writer is checked only by its own reader.
                DecompressLane[] readers = CompressionComparison.DecompressorsOf(Codec).Where(reader => reader.Library != lane.Library).ToArray();
                string detail = string.Empty;
                foreach (DecompressLane reader in readers) detail = CompressionComparison.RequireContent(reader, compressed, _data);
                return $"{detail}; compressed to {compressed.Length} bytes, read by {string.Join(", ", readers.Select(static reader => reader.Library))}";
            });
            _lanes.Add(lane.Library, lane.Compress);
        }
        CompressionComparison.RequireComparableSizes(streams);
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public byte[] OfficeIMO() => _lanes["OfficeIMO"](_data);

    [Benchmark]
    [BenchmarkCategory("library:System.IO.Compression", "case:Default")]
    public byte[] SystemIOCompression() => _lanes["System.IO.Compression"](_data);

    [Benchmark]
    [BenchmarkCategory("library:SharpCompress", "case:Default")]
    public byte[] SharpCompress() => _lanes["SharpCompress"](_data);

    [Benchmark]
    [BenchmarkCategory("library:SharpZipLib", "case:Default")]
    public byte[] SharpZipLib() => _lanes["SharpZipLib"](_data);

    [Benchmark]
    [BenchmarkCategory("library:ZstdSharp", "case:Default")]
    public byte[] ZstdSharp() => _lanes["ZstdSharp"](_data);

    [Benchmark]
    [BenchmarkCategory("library:OneCompress", "case:Default")]
    public byte[] OneCompress() => _lanes["OneCompress"](_data);

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Compression", "case:Default")]
    public byte[] Meziantou() => _lanes["Meziantou.Framework.Compression"](_data);
}
