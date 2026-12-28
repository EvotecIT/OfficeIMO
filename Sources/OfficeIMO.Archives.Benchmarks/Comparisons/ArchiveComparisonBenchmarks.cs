using System.Security.Cryptography;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Archives.Benchmarks.Codecs;

namespace OfficeIMO.Archives.Benchmarks.Comparisons;

/// <summary>The archive formats and inputs of the published comparisons, over the lanes of <see cref="ArchiveLanes"/>.</summary>
internal static class ArchiveComparison {
    internal const string Zip = "Zip";
    internal const string TarGzip = "TarGzip";
    internal const string TarZstandard = "TarZstandard";
    internal const string SevenZip = "SevenZip";
    internal const string Documents = "Documents";
    internal const string SourceCode = "SourceCode";

    // An archive that is this much larger than the smallest one was made with less effort.
    private const double LargestSizeRatio = 1.1;

    private static readonly IReadOnlyList<ReadLane> Readers = ArchiveLanes.Readers();
    private static readonly IReadOnlyList<CreateLane> Creators = ArchiveLanes.Creators();

    internal static ContainerInput Input(string files) {
        string kind = files switch {
            Documents => "documents",
            SourceCode => "source-tree",
            _ => throw new ArgumentOutOfRangeException(nameof(files), files, "Unknown archive input.")
        };
        return CodecCorpus.ContainerInputs(includeLarge: false).Single(input => input.Kind == kind && input.Size == "medium");
    }

    internal static bool CanRead(string library, string format) => Readers.Any(lane => lane.Format == LaneFormat(format) && Library(lane.Library) == library);

    internal static bool CanCreate(string library, string format) => Creators.Any(lane => lane.Format == LaneFormat(format) && Library(lane.Library) == library);

    internal static ReadLane[] ReadersOf(string format) => Readers.Where(lane => lane.Format == LaneFormat(format)).ToArray();

    internal static CreateLane[] CreatorsOf(string format) => Creators.Where(lane => lane.Format == LaneFormat(format)).ToArray();

    /// <summary>The archive all readers get, which another library than OfficeIMO writes.</summary>
    internal static byte[] CreateReference(string format, ContainerInput input) =>
        CreatorsOf(format).Single(lane => lane.Library == ContainerLanes.ReferenceCreator(LaneFormat(format))).Create(input);

    /// <summary>The library a lane is published under. Its name also says what completes the lane, such as a CRC-32 check.</summary>
    internal static string Library(string lane) => lane switch {
        "Meziantou" => "Meziantou.Framework.Compression",
        "System.Formats.Tar + GZipStream" => "System.IO.Compression",
        "System.Formats.Tar + ZstdSharp" => "ZstdSharp",
        _ => lane.Split(" + ")[0]
    };

    /// <summary>Requires the same files and bytes, whatever order the archive keeps them in.</summary>
    internal static string RequireFiles(ReadLane reader, byte[] archive, ContainerInput input) {
        Dictionary<string, byte[]> expected = input.Files.ToDictionary(static file => file.Path, static file => file.Data, StringComparer.Ordinal);
        foreach ((string path, ReadOnlyMemory<byte> data) in reader.ReadAll(archive)) {
            ComparisonValidation.Require(expected.Remove(path, out byte[]? source) && data.Span.SequenceEqual(source), $"{reader.Library} read {path} differently.");
        }
        ComparisonValidation.Require(expected.Count == 0, $"{reader.Library} missed {expected.Count} files.");
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        foreach ((_, byte[] data) in input.Files) hash.AppendData(data);
        return $"{input.Files.Count} files, {input.TotalBytes} bytes, SHA-256 {Convert.ToHexString(hash.GetHashAndReset())}";
    }

    internal static void RequireComparableSizes(IReadOnlyCollection<(string Library, byte[] Archive)> archives) {
        int smallest = archives.Min(static item => item.Archive.Length);
        foreach ((string library, byte[] archive) in archives) {
            ComparisonValidation.Require(archive.Length <= smallest * LargestSizeRatio, $"{library} wrote {archive.Length} bytes where another library needs {smallest}.");
        }
    }

    private static string LaneFormat(string format) => format switch {
        Zip => "zip-deflate",
        TarGzip => "tar.gz",
        TarZstandard => "tar.zst",
        SevenZip => "7z-lzma2",
        _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Unknown archive format.")
    };
}

internal sealed class ArchiveReadCells() : ComparisonCellsConfig(nameof(ArchiveReadBenchmarks.Format), ArchiveComparison.CanRead);

internal sealed class ArchiveCreateCells() : ComparisonCellsConfig(nameof(ArchiveCreateBenchmarks.Format), ArchiveComparison.CanCreate);

/// <summary>
/// Compares opening an archive in memory and reading every file into memory with its checksum verified. System.IO.Compression
/// and ZstdSharp read tar files together with System.Formats.Tar. No allocation column, because System.IO.Compression
/// decompresses in native code.
/// </summary>
[Config(typeof(ArchiveReadCells))]
public class ArchiveReadBenchmarks {
    private byte[] _archive = [];
    private Dictionary<string, Func<byte[], IReadOnlyList<(string, ReadOnlyMemory<byte>)>>> _readers = [];

    [Params(ArchiveComparison.Zip, ArchiveComparison.TarGzip, ArchiveComparison.TarZstandard, ArchiveComparison.SevenZip)]
    public string Format { get; set; } = string.Empty;

    [Params(ArchiveComparison.Documents, ArchiveComparison.SourceCode)]
    public string Files { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        ContainerInput input = ArchiveComparison.Input(Files);
        _archive = ArchiveComparison.CreateReference(Format, input);
        byte[] content = CodecCorpus.Random(256 * 1024, 7);
        byte[] damaged = ComparisonValidation.DamageStoredContent(
            ArchiveComparison.CreateReference(Format, new ContainerInput("media", "one", [("media/clip.bin", content)])), content);
        foreach (ReadLane reader in ArchiveComparison.ReadersOf(Format)) {
            string library = ArchiveComparison.Library(reader.Library);
            ComparisonValidation.Record(library, $"Format={Format}; Files={Files}", () => {
                ComparisonValidation.RequireRejected(() => reader.ReadAll(damaged), $"{reader.Library}: a {Format} file");
                return ArchiveComparison.RequireFiles(reader, _archive, input) + "; a changed byte is rejected";
            });
            _readers.Add(library, reader.ReadAll);
        }
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public object OfficeIMO() => _readers["OfficeIMO"](_archive);

    [Benchmark]
    [BenchmarkCategory("library:System.IO.Compression", "case:Default")]
    public object SystemIOCompression() => _readers["System.IO.Compression"](_archive);

    [Benchmark]
    [BenchmarkCategory("library:SharpCompress", "case:Default")]
    public object SharpCompress() => _readers["SharpCompress"](_archive);

    [Benchmark]
    [BenchmarkCategory("library:SharpZipLib", "case:Default")]
    public object SharpZipLib() => _readers["SharpZipLib"](_archive);

    [Benchmark]
    [BenchmarkCategory("library:ZstdSharp", "case:Default")]
    public object ZstdSharp() => _readers["ZstdSharp"](_archive);

    [Benchmark]
    [BenchmarkCategory("library:OneArchive", "case:Default")]
    public object OneArchive() => _readers["OneArchive"](_archive);

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Compression", "case:Default")]
    public object Meziantou() => _readers["Meziantou.Framework.Compression"](_archive);
}

/// <summary>Compares creating an archive in memory from files in memory at each format's usual level.</summary>
[Config(typeof(ArchiveCreateCells))]
public class ArchiveCreateBenchmarks {
    private ContainerInput _input = null!;
    private Dictionary<string, Func<ContainerInput, byte[]>> _creators = [];

    [Params(ArchiveComparison.Zip, ArchiveComparison.TarGzip, ArchiveComparison.TarZstandard, ArchiveComparison.SevenZip)]
    public string Format { get; set; } = string.Empty;

    [Params(ArchiveComparison.Documents, ArchiveComparison.SourceCode)]
    public string Files { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        _input = ArchiveComparison.Input(Files);
        var archives = new List<(string Library, byte[] Archive)>();
        foreach (CreateLane creator in ArchiveComparison.CreatorsOf(Format)) {
            string library = ArchiveComparison.Library(creator.Library);
            ComparisonValidation.Record(library, $"Format={Format}; Files={Files}", () => {
                byte[] archive = creator.Create(_input);
                archives.Add((library, archive));
                ComparisonValidation.Require(Format != ArchiveComparison.TarZstandard || ArchiveLanes.HasZstandardChecksum(archive), $"{library} wrote no checksum.");
                // Every other library must read the same files back, so no writer is checked only by its own reader.
                ReadLane[] readers = ArchiveComparison.ReadersOf(Format).Where(reader => ArchiveComparison.Library(reader.Library) != library).ToArray();
                string detail = string.Empty;
                foreach (ReadLane reader in readers) detail = ArchiveComparison.RequireFiles(reader, archive, _input);
                return $"{detail}; archive of {archive.Length} bytes read by {string.Join(", ", readers.Select(static reader => ArchiveComparison.Library(reader.Library)))}";
            });
            _creators.Add(library, creator.Create);
        }
        ArchiveComparison.RequireComparableSizes(archives);
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public byte[] OfficeIMO() => _creators["OfficeIMO"](_input);

    [Benchmark]
    [BenchmarkCategory("library:System.IO.Compression", "case:Default")]
    public byte[] SystemIOCompression() => _creators["System.IO.Compression"](_input);

    [Benchmark]
    [BenchmarkCategory("library:SharpCompress", "case:Default")]
    public byte[] SharpCompress() => _creators["SharpCompress"](_input);

    [Benchmark]
    [BenchmarkCategory("library:SharpZipLib", "case:Default")]
    public byte[] SharpZipLib() => _creators["SharpZipLib"](_input);

    [Benchmark]
    [BenchmarkCategory("library:ZstdSharp", "case:Default")]
    public byte[] ZstdSharp() => _creators["ZstdSharp"](_input);

    [Benchmark]
    [BenchmarkCategory("library:OneArchive", "case:Default")]
    public byte[] OneArchive() => _creators["OneArchive"](_input);

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Compression", "case:Default")]
    public byte[] Meziantou() => _creators["Meziantou.Framework.Compression"](_input);
}
