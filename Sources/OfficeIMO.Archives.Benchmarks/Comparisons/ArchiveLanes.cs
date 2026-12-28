using System.Formats.Tar;
using System.IO.Compression;
using ICSharpCode.SharpZipLib.Tar;
using OfficeIMO.Archives.Benchmarks.Codecs;
using RecursiveAI.OneArchive;
using Mz = Meziantou.Framework.Compression;
using ScArchiveFactory = SharpCompress.Archives.ArchiveFactory;
using ScCompressionMode = SharpCompress.Compressors.CompressionMode;
using ScGZipStream = SharpCompress.Compressors.Deflate.GZipStream;
using ScReaderOptions = SharpCompress.Readers.ReaderOptions;
using ScTarReader = SharpCompress.Readers.Tar.TarReader;
using SzlGZipInput = ICSharpCode.SharpZipLib.GZip.GZipInputStream;

namespace OfficeIMO.Archives.Benchmarks.Comparisons;

/// <summary>
/// Reading lanes that all check the same thing. A tar reader stops at the end mark inside the compressed stream, before
/// the checksum that follows it, so the tar.gz lanes read the stream to its end. SharpCompress returns 7z content unchecked, so
/// its lane compares the CRC-32. The other lanes are those of the <c>containers</c> command.
/// </summary>
internal static class ArchiveLanes {
    private static readonly DateTimeOffset Timestamp = new(2026, 1, 2, 3, 4, 6, TimeSpan.Zero);

    internal static IReadOnlyList<ReadLane> Readers() => [
        .. ContainerLanes.Readers().Where(static lane => lane.Library == "OfficeIMO" ||
            lane.Format == "zip-deflate" && lane.Library != "OneArchive" ||
            lane is { Format: "7z-lzma2" or "tar.zst", Library: "Meziantou" }),
        new("7z-lzma2", "SharpCompress + CRC-32", ReadSharpCompressSevenZip),
        new("zip-deflate", "OneArchive", ReadOneArchive),
        new("7z-lzma2", "OneArchive", ReadOneArchive),
        new("tar.gz", "OneArchive", ReadOneArchive),
        new("tar.zst", "OneArchive", ReadOneArchive),
        new("tar.gz", "System.Formats.Tar + GZipStream", static data => ReadDotnetTar(new GZipStream(Open(data), CompressionMode.Decompress))),
        new("tar.zst", "System.Formats.Tar + ZstdSharp", static data => ReadDotnetTar(new ZstdSharp.DecompressionStream(Open(data)))),
        new("tar.gz", "SharpCompress", ReadSharpCompressTarGz),
        new("tar.gz", "SharpZipLib", ReadSharpZipLibTar),
        // The library itself decompresses gzip with System.IO.Compression.
        new("tar.gz", "Meziantou", static data => ReadMeziantouTar(new GZipStream(Open(data), CompressionMode.Decompress)))
    ];

    internal static IReadOnlyList<CreateLane> Creators() => [
        .. ContainerLanes.Creators().Where(static lane => lane is not { Format: "tar.zst", Library: "System.Formats.Tar + ZstdSharp" }),
        new("tar.zst", "System.Formats.Tar + ZstdSharp", CreateZstdSharpTar)
    ];

    /// <summary>Whether a Zstandard frame ends with a checksum of its content (RFC 8878, section 3.1.1.1.1).</summary>
    internal static bool HasZstandardChecksum(byte[] frame) => (frame[4] & 4) != 0;

    private static MemoryStream Open(byte[] data) => new(data, writable: false);

    private static byte[] CreateZstdSharpTar(ContainerInput input) {
        using var output = new MemoryStream();
        using (var compressed = new ZstdSharp.CompressionStream(output, 3, leaveOpen: true)) {
            compressed.SetParameter(ZstdSharp.Unsafe.ZSTD_cParameter.ZSTD_c_checksumFlag, 1);
            using var tar = new TarWriter(compressed, TarEntryFormat.Ustar, leaveOpen: true);
            foreach ((string path, byte[] data) in input.Files) {
                tar.WriteEntry(new UstarTarEntry(TarEntryType.RegularFile, path) { ModificationTime = Timestamp, DataStream = Open(data) });
            }
        }
        return output.ToArray();
    }

    private static List<(string, ReadOnlyMemory<byte>)> ReadDotnetTar(Stream decompressed) {
        using (decompressed)
        using (var tar = new System.Formats.Tar.TarReader(decompressed)) {
            var files = new List<(string, ReadOnlyMemory<byte>)>();
            while (tar.GetNextEntry() is { } entry) {
                if (entry.EntryType is not (TarEntryType.RegularFile or TarEntryType.V7RegularFile)) continue;
                files.Add((entry.Name, entry.DataStream == null ? ReadOnlyMemory<byte>.Empty : ReadExactly(entry.DataStream, entry.Length)));
            }
            ReadToEnd(decompressed);
            return files;
        }
    }

    // SharpCompress 0.50.12 can't read a tar from its own decompression stream, and its tar.gz reader never reaches the
    // checksum. Decompressing the tar to memory first checks it and takes about as long. For tar.zst that detour takes
    // longer than the usual reader, so SharpCompress has no tar.zst lane.
    private static List<(string, ReadOnlyMemory<byte>)> ReadSharpCompressTarGz(byte[] data) {
        using var tar = new MemoryStream();
        using (var decompressing = new ScGZipStream(Open(data), ScCompressionMode.Decompress)) decompressing.CopyTo(tar);
        tar.Position = 0;
        using SharpCompress.Readers.IReader reader = ScTarReader.OpenReader(tar, new ScReaderOptions());
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        while (reader.MoveToNextEntry()) {
            if (reader.Entry.IsDirectory) continue;
            using Stream stream = reader.OpenEntryStream();
            files.Add((reader.Entry.Key!, ReadExactly(stream, reader.Entry.Size)));
        }
        return files;
    }

    private static List<(string, ReadOnlyMemory<byte>)> ReadSharpCompressSevenZip(byte[] data) {
        using var archive = ScArchiveFactory.OpenArchive(Open(data), new ScReaderOptions());
        using SharpCompress.Readers.IReader reader = archive.ExtractAllEntries();
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        while (reader.MoveToNextEntry()) {
            if (reader.Entry.IsDirectory) continue;
            using Stream stream = reader.OpenEntryStream();
            byte[] content = ReadExactly(stream, reader.Entry.Size);
            if (System.IO.Hashing.Crc32.HashToUInt32(content) != (uint)reader.Entry.Crc) throw new InvalidDataException("A 7z file does not match its CRC-32.");
            files.Add((reader.Entry.Key!, content));
        }
        return files;
    }

    private static List<(string, ReadOnlyMemory<byte>)> ReadSharpZipLibTar(byte[] data) {
        using var gzip = new SzlGZipInput(Open(data));
        using var tar = new TarInputStream(gzip, System.Text.Encoding.UTF8);
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        while (tar.GetNextEntry() is { } entry) {
            if (entry.IsDirectory) continue;
            files.Add((entry.Name, ReadExactly(tar, entry.Size)));
        }
        ReadToEnd(gzip);
        return files;
    }

    // The sequential reader decompresses an archive once. Opening the listed entries one by one starts a compressed tar
    // again for each of them.
    private static List<(string, ReadOnlyMemory<byte>)> ReadOneArchive(byte[] data) {
        using Archive archive = Archive.Open(Open(data), new ArchiveOpenOptions { Limits = new ArchiveLimits { MaxTotalSize = 1L << 32, MaxEntryCount = 1_000_000, MaxExpansionRatio = long.MaxValue } });
        using RecursiveAI.OneArchive.ArchiveReader reader = archive.OpenReader();
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        while (reader.GetNextEntry() is { } entry) {
            if (entry.Kind != RecursiveAI.OneArchive.ArchiveEntryKind.File) continue;
            using Stream stream = reader.OpenEntryStream();
            files.Add((entry.Name, ReadExactly(stream, entry.Size)));
        }
        return files;
    }

    private static List<(string, ReadOnlyMemory<byte>)> ReadMeziantouTar(Stream decompressed) {
        using (decompressed)
        using (Mz.ArchiveReader reader = Mz.ArchiveReader.Create(decompressed, options: null, leaveOpen: true)) {
            var files = new List<(string, ReadOnlyMemory<byte>)>();
            while (reader.MoveToNextEntry()) {
                if (reader.Entry!.IsDirectory) continue;
                using Stream stream = reader.OpenEntryStream();
                files.Add((reader.Entry.FullName, ReadExactly(stream, reader.Entry.Length)));
            }
            ReadToEnd(decompressed);
            return files;
        }
    }

    private static byte[] ReadExactly(Stream stream, long length) {
        var data = new byte[length];
        stream.ReadExactly(data);
        return data;
    }

    private static void ReadToEnd(Stream stream) {
        Span<byte> rest = stackalloc byte[4096];
        while (stream.Read(rest) > 0) { }
    }
}
