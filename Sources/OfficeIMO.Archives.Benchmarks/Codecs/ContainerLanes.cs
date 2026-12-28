using System.Formats.Tar;
using System.IO.Compression;
using ICSharpCode.SharpZipLib.Tar;
using ICSharpCode.SharpZipLib.Zip;
using RecursiveAI.OneArchive;
using SharpCompress.Common;
using SharpCompress.Readers;
using SharpCompress.Writers;
using Mz = Meziantou.Framework.Compression;
using OfficeArchiveFormat = OfficeIMO.Archives.ArchiveFormat;
using OneArchiveEntry = RecursiveAI.OneArchive.ArchiveEntry;
using OneEntryKind = RecursiveAI.OneArchive.ArchiveEntryKind;
using ScArchiveFactory = SharpCompress.Archives.ArchiveFactory;
using ScArchiveType = SharpCompress.Common.ArchiveType;
using ScReaderOptions = SharpCompress.Readers.ReaderOptions;
using ScZipWriterOptions = SharpCompress.Writers.Zip.ZipWriterOptions;
using SioZipArchive = System.IO.Compression.ZipArchive;
using SzlGZipInput = ICSharpCode.SharpZipLib.GZip.GZipInputStream;
using SzlGZipOutput = ICSharpCode.SharpZipLib.GZip.GZipOutputStream;
using SzlTarEntry = ICSharpCode.SharpZipLib.Tar.TarEntry;
using SzlZipEntry = ICSharpCode.SharpZipLib.Zip.ZipEntry;

namespace OfficeIMO.Archives.Benchmarks.Codecs;

/// <summary>One library's way to build an archive of a format from in-memory files.</summary>
internal sealed record CreateLane(string Format, string Library, Func<ContainerInput, byte[]> Create);

/// <summary>
/// One library's way to read every regular file of an archive into memory, returned as path and bytes in archive
/// order. Reading to memory keeps disk speed out of the comparison. Every ZIP lane checks each file's CRC-32: where the
/// library leaves that to its caller, the lane does it.
/// </summary>
internal sealed record ReadLane(string Format, string Library, Func<byte[], IReadOnlyList<(string Path, ReadOnlyMemory<byte> Data)>> ReadAll);

/// <summary>One library's way to list an archive's regular files without reading their contents.</summary>
internal sealed record ListLane(string Format, string Library, Func<byte[], IReadOnlyList<(string Path, long Length)>> List);

internal static class ContainerLanes {
    internal static readonly string[] CreatedFormats = { "zip-stored", "zip-deflate", "7z-lzma2", "tar", "tar.gz", "tar.zst" };
    private static readonly DateTimeOffset Timestamp = new(2026, 1, 2, 3, 4, 6, TimeSpan.Zero);

    static ContainerLanes() {
        ArchiveCodecs.AddDeflate();
        ArchiveCodecs.AddZstd();
        ArchiveCodecs.AddLzma();
        ArchiveCodecs.AddXz();
        ArchiveCodecs.AddBZip2();
        ArchiveCodecs.AddLz4();
    }

    private static ArchiveReaderOptions OfficeInspection => new();

    private static ArchiveOpenOptions OneOpen => new() {
        Limits = new ArchiveLimits { MaxTotalSize = 4L * 1024 * 1024 * 1024, MaxEntryCount = 1_000_000, MaxExpansionRatio = long.MaxValue }
    };

    internal static IReadOnlyList<CreateLane> Creators() => new CreateLane[] {
        new("zip-stored", "OfficeIMO", input => OfficeWrite(input, OfficeArchiveFormat.Zip, new ZipArchiveWriterOptions { Compression = ArchiveCompression.Stored })),
        new("zip-stored", "System.IO.Compression", input => SioZip(input, CompressionLevel.NoCompression)),
        new("zip-stored", "SharpCompress", input => ScWrite(input, ScArchiveType.Zip, new ScZipWriterOptions(CompressionType.None))),
        new("zip-stored", "SharpZipLib", input => SzlZip(input, stored: true)),
        new("zip-stored", "OneArchive", input => OneWrite(input, new ArchiveCreateOptions { LeaveOpen = true, Format = RecursiveAI.OneArchive.ArchiveFormat.Zip, Zip = new() { Method = RecursiveAI.OneArchive.Zip.ZipMethod.Store } })),
        new("zip-stored", "Meziantou", input => MzZip(input, Mz.ZipCompressionMethod.Stored)),

        new("zip-deflate", "OfficeIMO", input => OfficeWrite(input, OfficeArchiveFormat.Zip, new ZipArchiveWriterOptions { Compression = ArchiveCompression.Deflate })),
        new("zip-deflate", "System.IO.Compression", input => SioZip(input, CompressionLevel.Optimal)),
        new("zip-deflate", "SharpCompress", input => ScWrite(input, ScArchiveType.Zip, new ScZipWriterOptions(CompressionType.Deflate, SharpCompress.Compressors.Deflate.CompressionLevel.Default))),
        new("zip-deflate", "SharpZipLib", input => SzlZip(input, stored: false)),
        new("zip-deflate", "OneArchive", input => OneWrite(input, new ArchiveCreateOptions { LeaveOpen = true, Format = RecursiveAI.OneArchive.ArchiveFormat.Zip, Zip = new() { Method = RecursiveAI.OneArchive.Zip.ZipMethod.Deflate } })),
        new("zip-deflate", "Meziantou", input => MzZip(input, Mz.ZipCompressionMethod.Deflate)),

        new("7z-lzma2", "OfficeIMO", input => OfficeWrite(input, OfficeArchiveFormat.SevenZip, new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Lzma2 })),
        new("7z-lzma2", "OneArchive", input => OneWrite(input, new ArchiveCreateOptions { LeaveOpen = true, Format = RecursiveAI.OneArchive.ArchiveFormat.SevenZip, SevenZip = new() { Method = RecursiveAI.OneArchive.SevenZip.SevenZipMethod.Lzma2 } })),
        new("7z-lzma2", "Meziantou", MzSevenZip),

        new("tar", "OfficeIMO", input => OfficeWrite(input, OfficeArchiveFormat.Tar)),
        new("tar", "System.Formats.Tar", input => DotnetTar(input, stream => stream)),

        new("tar.gz", "OfficeIMO", input => OfficeWrite(input, OfficeArchiveFormat.TarGZip)),
        new("tar.gz", "System.Formats.Tar + GZipStream", input => DotnetTar(input, stream => new GZipStream(stream, CompressionLevel.Optimal, leaveOpen: true))),
        new("tar.gz", "SharpCompress", input => ScWrite(input, ScArchiveType.Tar, new SharpCompress.Writers.Tar.TarWriterOptions(CompressionType.GZip, true) { CompressionLevel = 6 })),
        new("tar.gz", "SharpZipLib", SzlTarGz),
        new("tar.gz", "OneArchive", input => OneWrite(input, new ArchiveCreateOptions { LeaveOpen = true, Format = RecursiveAI.OneArchive.ArchiveFormat.Tar, Compression = RecursiveAI.OneArchive.ArchiveCompression.Gzip })),

        new("tar.zst", "OfficeIMO", input => OfficeWrite(input, OfficeArchiveFormat.TarZstandard)),
        new("tar.zst", "System.Formats.Tar + ZstdSharp", input => DotnetTar(input, stream => new ZstdSharp.CompressionStream(stream, 3, leaveOpen: true))),
        new("tar.zst", "OneArchive", input => OneWrite(input, new ArchiveCreateOptions { LeaveOpen = true, Format = RecursiveAI.OneArchive.ArchiveFormat.Tar, Compression = RecursiveAI.OneArchive.ArchiveCompression.Zstd }))
    };

    internal static IReadOnlyList<ReadLane> Readers() {
        var lanes = new List<ReadLane>();
        foreach (string format in new[] { "zip-stored", "zip-deflate" }) {
            lanes.Add(new(format, "OfficeIMO", OfficeRead));
            lanes.Add(new(format, "System.IO.Compression + CRC-32", SioZipRead));
            lanes.Add(new(format, "SharpCompress + CRC-32", ScArchiveRead));
            lanes.Add(new(format, "SharpZipLib + CRC-32", SzlZipRead));
            lanes.Add(new(format, "OneArchive", OneRead));
            lanes.Add(new(format, "Meziantou", MzArchiveRead));
        }
        lanes.Add(new("7z-lzma2", "OfficeIMO", OfficeRead));
        lanes.Add(new("7z-lzma2", "SharpCompress", ScArchiveRead));
        lanes.Add(new("7z-lzma2", "OneArchive", OneRead));
        lanes.Add(new("7z-lzma2", "Meziantou", MzArchiveRead));

        lanes.Add(new("tar", "OfficeIMO", OfficeRead));
        lanes.Add(new("tar", "System.Formats.Tar", data => DotnetTarRead(new MemoryStream(data, writable: false))));
        lanes.Add(new("tar", "SharpCompress", data => ScForwardRead(new MemoryStream(data, writable: false))));
        lanes.Add(new("tar", "Meziantou", data => MzForwardRead(new MemoryStream(data, writable: false))));

        lanes.Add(new("tar.gz", "OfficeIMO", OfficeRead));
        lanes.Add(new("tar.gz", "System.Formats.Tar + GZipStream", data => DotnetTarRead(new GZipStream(new MemoryStream(data), CompressionMode.Decompress))));
        lanes.Add(new("tar.gz", "SharpCompress + CRC-32", data => ScForwardRead(CodecLanes.ScGzipDecode(data))));
        lanes.Add(new("tar.gz", "SharpZipLib", SzlTarGzRead));
        lanes.Add(new("tar.gz", "OneArchive", OneForwardRead));
        lanes.Add(new("tar.gz", "Meziantou", data => MzForwardRead(new GZipStream(new MemoryStream(data, writable: false), CompressionMode.Decompress))));

        lanes.Add(new("tar.zst", "OfficeIMO", OfficeRead));
        lanes.Add(new("tar.zst", "System.Formats.Tar + ZstdSharp", data => DotnetTarRead(new ZstdSharp.DecompressionStream(new MemoryStream(data)))));
        lanes.Add(new("tar.zst", "SharpCompress", data => ScForwardRead(new MemoryStream(data, writable: false))));
        lanes.Add(new("tar.zst", "OneArchive", OneForwardRead));
        lanes.Add(new("tar.zst", "Meziantou", data => MzForwardRead(new MemoryStream(data, writable: false))));

        lanes.Add(new("rar5", "OfficeIMO", OfficeRead));
        lanes.Add(new("rar5", "SharpCompress", ScArchiveRead));
        lanes.Add(new("rar5", "OneArchive", OneRead));
        lanes.Add(new("rar5", "Meziantou", MzArchiveRead));

        lanes.Add(new("cab", "OfficeIMO", OfficeRead));
        lanes.Add(new("cab", "OneArchive", OneRead));
        return lanes;
    }

    internal static IReadOnlyList<ListLane> Listers() {
        var lanes = new List<ListLane>();
        foreach (string format in CreatedFormats.Append("rar5").Append("cab")) {
            lanes.Add(new(format, "OfficeIMO", static data => {
                using ArchiveReader inspection = ArchiveReader.Open(new MemoryStream(data, writable: false), OfficeInspection);
                return inspection.Entries.Where(static entry => entry.Kind == global::OfficeIMO.Archives.ArchiveEntryKind.File).Select(static entry => (entry.Path, entry.Length)).ToList();
            }));
            lanes.Add(new(format, "OneArchive", static data => {
                using Archive archive = Archive.Open(new MemoryStream(data, writable: false), OneOpen);
                return archive.EnumerateEntries().Where(static entry => entry.Kind == OneEntryKind.File).Select(static entry => (entry.Name, entry.Size)).ToList();
            }));
            if (format == "tar") {
                lanes.Add(new(format, "System.Formats.Tar", static data => {
                    using var tar = new TarReader(new MemoryStream(data, writable: false));
                    var files = new List<(string, long)>();
                    for (System.Formats.Tar.TarEntry? entry = tar.GetNextEntry(); entry != null; entry = tar.GetNextEntry())
                        if (entry.EntryType is TarEntryType.RegularFile or TarEntryType.V7RegularFile) files.Add((entry.Name, entry.Length));
                    return files;
                }));
            }
            if (format.StartsWith("zip", StringComparison.Ordinal)) {
                lanes.Add(new(format, "System.IO.Compression", static data => {
                    using var archive = new SioZipArchive(new MemoryStream(data, writable: false), ZipArchiveMode.Read);
                    return archive.Entries.Where(static entry => !entry.FullName.EndsWith('/')).Select(static entry => (entry.FullName, entry.Length)).ToList();
                }));
            }
            // These two keep a directory of entries only for formats that have one; TAR is read forward instead.
            if (format == "cab" || format.StartsWith("tar", StringComparison.Ordinal)) continue;
            lanes.Add(new(format, "Meziantou", static data => {
                using Mz.Archive archive = Mz.ArchiveFile.Open(new MemoryStream(data, writable: false), leaveOpen: false);
                return archive.Entries.Where(static entry => !entry.IsDirectory).Select(static entry => (entry.FullName, entry.Length)).ToList();
            }));
            lanes.Add(new(format, "SharpCompress", static data => {
                using var archive = ScArchiveFactory.OpenArchive(new MemoryStream(data, writable: false), new ScReaderOptions());
                return archive.Entries.Where(static entry => !entry.IsDirectory).Select(static entry => (entry.Key!, entry.Size)).ToList();
            }));
        }
        return lanes;
    }

    /// <summary>The library whose archive every reader of a created format reads in the read-all lanes.</summary>
    internal static string ReferenceCreator(string format) => format switch {
        "zip-stored" or "zip-deflate" => "System.IO.Compression",
        "7z-lzma2" => "OneArchive",
        "tar" => "System.Formats.Tar",
        "tar.gz" => "System.Formats.Tar + GZipStream",
        "tar.zst" => "System.Formats.Tar + ZstdSharp",
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

    /// <summary>A cabinet built by OfficeIMO's MSZIP writer, the only cabinet writer among these libraries.</summary>
    internal static byte[] CreateCabinet(ContainerInput input) =>
        OfficeWrite(input, OfficeArchiveFormat.Cab);

    private static byte[] OfficeWrite(ContainerInput input, OfficeArchiveFormat format, ArchiveWriterOptions? options = null) {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, format, LeaveOpen(options))) {
            foreach ((string path, byte[] data) in input.Files) writer.Add(ArchiveWriteEntry.File(path, data, Timestamp));
            writer.Complete();
        }
        return output.ToArray();
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> OfficeRead(byte[] data) {
        using ArchiveReader inspection = ArchiveReader.Open(new MemoryStream(data, writable: false), OfficeInspection);
        return inspection.ReadFiles(static entry => entry.Kind == global::OfficeIMO.Archives.ArchiveEntryKind.File).Select(static file => (file.Entry.Path, file.Bytes)).ToList();
    }

    private static byte[] SioZip(ContainerInput input, CompressionLevel level) {
        using var output = new MemoryStream();
        using (var archive = new SioZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach ((string path, byte[] data) in input.Files) {
                System.IO.Compression.ZipArchiveEntry entry = archive.CreateEntry(path, level);
                entry.LastWriteTime = Timestamp;
                using Stream stream = entry.Open();
                stream.Write(data);
            }
        }
        return output.ToArray();
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> SioZipRead(byte[] data) {
        using var archive = new SioZipArchive(new MemoryStream(data, writable: false), ZipArchiveMode.Read);
        var files = new List<(string, ReadOnlyMemory<byte>)>(archive.Entries.Count);
        foreach (System.IO.Compression.ZipArchiveEntry entry in archive.Entries) {
            if (entry.FullName.EndsWith('/')) continue;
            using Stream stream = entry.Open();
            files.Add((entry.FullName, CheckCrc(ReadExactly(stream, entry.Length), entry.Crc32)));
        }
        return files;
    }

    private static byte[] ScWrite(ContainerInput input, ScArchiveType type, SharpCompress.Common.Options.IWriterOptions options) {
        using var output = new MemoryStream();
        using (IWriter writer = WriterFactory.OpenWriter(output, type, options)) {
            foreach ((string path, byte[] data) in input.Files) writer.Write(path, new MemoryStream(data, writable: false), Timestamp.UtcDateTime);
        }
        return output.ToArray();
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> ScArchiveRead(byte[] data) {
        using var archive = ScArchiveFactory.OpenArchive(new MemoryStream(data, writable: false), new ScReaderOptions());
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        if (archive.IsSolid) {
            using IReader reader = archive.ExtractAllEntries();
            while (reader.MoveToNextEntry()) {
                if (reader.Entry.IsDirectory) continue;
                using Stream stream = reader.OpenEntryStream();
                files.Add((reader.Entry.Key!, ReadExactly(stream, reader.Entry.Size)));
            }
            return files;
        }
        foreach (var entry in archive.Entries) {
            if (entry.IsDirectory) continue;
            using Stream stream = entry.OpenEntryStream();
            byte[] content = ReadExactly(stream, entry.Size);
            files.Add((entry.Key!, archive.Type == ScArchiveType.Zip ? CheckCrc(content, entry.Crc) : content));
        }
        return files;
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> ScForwardRead(Stream source) {
        using Stream owned = source;
        using IReader reader = ReaderFactory.OpenReader(source, new ScReaderOptions { LeaveStreamOpen = true });
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        while (reader.MoveToNextEntry()) {
            if (reader.Entry.IsDirectory) continue;
            using Stream stream = reader.OpenEntryStream();
            files.Add((reader.Entry.Key!, ReadExactly(stream, reader.Entry.Size)));
        }
        ReadToEnd(source);
        return files;
    }

    private static byte[] SzlZip(ContainerInput input, bool stored) {
        using var output = new MemoryStream();
        using (var zip = new ZipOutputStream(output) { IsStreamOwner = false }) {
            zip.SetLevel(stored ? 0 : 6);
            foreach ((string path, byte[] data) in input.Files) {
                var entry = new SzlZipEntry(path) { DateTime = Timestamp.UtcDateTime, Size = data.Length };
                if (stored) {
                    var crc = new ICSharpCode.SharpZipLib.Checksum.Crc32();
                    crc.Update(data);
                    entry.CompressionMethod = CompressionMethod.Stored;
                    entry.CompressedSize = data.Length;
                    entry.Crc = crc.Value;
                }
                zip.PutNextEntry(entry);
                zip.Write(data, 0, data.Length);
                zip.CloseEntry();
            }
        }
        return output.ToArray();
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> SzlZipRead(byte[] data) {
        using var zip = new ICSharpCode.SharpZipLib.Zip.ZipFile(new MemoryStream(data, writable: false));
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        foreach (SzlZipEntry entry in zip) {
            if (!entry.IsFile) continue;
            using Stream stream = zip.GetInputStream(entry);
            files.Add((entry.Name, CheckCrc(ReadExactly(stream, entry.Size), entry.Crc)));
        }
        return files;
    }

    private static byte[] SzlTarGz(ContainerInput input) {
        using var output = new MemoryStream();
        using (var gzip = new SzlGZipOutput(output) { IsStreamOwner = false })
        using (var tar = new TarOutputStream(gzip, System.Text.Encoding.UTF8) { IsStreamOwner = false }) {
            foreach ((string path, byte[] data) in input.Files) {
                SzlTarEntry entry = SzlTarEntry.CreateTarEntry(path);
                entry.Size = data.Length;
                entry.ModTime = Timestamp.UtcDateTime;
                tar.PutNextEntry(entry);
                tar.Write(data, 0, data.Length);
                tar.CloseEntry();
            }
        }
        return output.ToArray();
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> SzlTarGzRead(byte[] data) {
        var decompressed = new SzlGZipInput(new MemoryStream(data, writable: false));
        using var tar = new TarInputStream(decompressed, System.Text.Encoding.UTF8);
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        for (SzlTarEntry? entry = tar.GetNextEntry(); entry != null; entry = tar.GetNextEntry()) {
            if (entry.IsDirectory) continue;
            files.Add((entry.Name, ReadExactly(tar, entry.Size)));
        }
        ReadToEnd(decompressed);
        return files;
    }

    private static byte[] DotnetTar(ContainerInput input, Func<Stream, Stream> compress) {
        using var output = new MemoryStream();
        using (Stream compressed = compress(output))
        using (var tar = new TarWriter(compressed, TarEntryFormat.Ustar, leaveOpen: true)) {
            foreach ((string path, byte[] data) in input.Files) {
                var entry = new UstarTarEntry(TarEntryType.RegularFile, path) { ModificationTime = Timestamp, DataStream = new MemoryStream(data, writable: false) };
                tar.WriteEntry(entry);
            }
        }
        return output.ToArray();
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> DotnetTarRead(Stream decompressed) {
        using (decompressed)
        using (var tar = new TarReader(decompressed)) {
            var files = new List<(string, ReadOnlyMemory<byte>)>();
            for (System.Formats.Tar.TarEntry? entry = tar.GetNextEntry(); entry != null; entry = tar.GetNextEntry()) {
                if (entry.EntryType is not (TarEntryType.RegularFile or TarEntryType.V7RegularFile)) continue;
                files.Add((entry.Name, entry.DataStream == null ? ReadOnlyMemory<byte>.Empty : ReadExactly(entry.DataStream, entry.Length)));
            }
            ReadToEnd(decompressed);
            return files;
        }
    }

    private static byte[] OneWrite(ContainerInput input, ArchiveCreateOptions options) {
        using var output = new MemoryStream();
        ArchiveBuilder builder = Archive.Create(output, options);
        foreach ((string path, byte[] data) in input.Files) {
            builder.Add(new OneArchiveEntry { Name = path, Kind = OneEntryKind.File, Size = data.Length, ModifiedTime = Timestamp }, data);
        }
        builder.Save(CancellationToken.None);
        return output.ToArray();
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> OneRead(byte[] data) {
        using Archive archive = Archive.Open(new MemoryStream(data, writable: false), OneOpen);
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        foreach (OneArchiveEntry entry in archive.Entries) {
            if (entry.Kind != OneEntryKind.File) continue;
            using Stream stream = archive.OpenEntry(entry);
            files.Add((entry.Name, ReadExactly(stream, entry.Size)));
        }
        return files;
    }

    private static byte[] MzZip(ContainerInput input, Mz.ZipCompressionMethod method) {
        using var output = new MemoryStream();
        using (var archive = new Mz.ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true, readerOptions: null, new Mz.ZipCompressionOptions { CompressionMethod = method })) {
            foreach ((string path, byte[] data) in input.Files) {
                using Stream stream = archive.CreateEntry(path, new Mz.ZipEntryOptions { LastWriteTime = Timestamp }).Open();
                stream.Write(data);
            }
        }
        return output.ToArray();
    }

    private static byte[] MzSevenZip(ContainerInput input) {
        using var output = new MemoryStream();
        var options = new Mz.SevenZipCompressionOptions { Method = Mz.SevenZipCompressionMethod.Lzma2 };
        using (var archive = new Mz.SevenZipArchive(output, Mz.SevenZipArchiveMode.Create, leaveOpen: true, readerOptions: null, options)) {
            foreach ((string path, byte[] data) in input.Files) {
                Mz.SevenZipArchiveEntry entry = archive.CreateEntry(path);
                entry.SetLastWriteTime(Timestamp);
                using Stream stream = entry.Open();
                stream.Write(data);
            }
        }
        return output.ToArray();
    }

    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> MzArchiveRead(byte[] data) {
        using Mz.Archive archive = Mz.ArchiveFile.Open(new MemoryStream(data, writable: false), leaveOpen: false);
        var files = new List<(string, ReadOnlyMemory<byte>)>(archive.Entries.Count);
        foreach (Mz.ArchiveEntry entry in archive.Entries) {
            if (entry.IsDirectory) continue;
            using Stream stream = entry.Open();
            files.Add((entry.FullName, ReadExactly(stream, entry.Length)));
        }
        return files;
    }

    // Tar has no directory of entries, so it is read with the library's forward-only reader.
    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> MzForwardRead(Stream source) {
        using Stream owned = source;
        using Mz.ArchiveReader reader = Mz.ArchiveReader.Create(source, leaveOpen: true);
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        while (reader.MoveToNextEntry()) {
            if (reader.Entry!.IsDirectory) continue;
            using Stream stream = reader.OpenEntryStream();
            files.Add((reader.Entry.FullName, ReadExactly(stream, reader.Entry.Length)));
        }
        ReadToEnd(source);
        return files;
    }

    // A compressed TAR can only be read from its start, so asking for one entry after another by name would decode it again
    // for each. The reader goes through it once, and verifies the compression format's checksum at the end.
    private static IReadOnlyList<(string, ReadOnlyMemory<byte>)> OneForwardRead(byte[] data) {
        using Archive archive = Archive.Open(new MemoryStream(data, writable: false), OneOpen);
        using RecursiveAI.OneArchive.ArchiveReader reader = archive.OpenReader();
        var files = new List<(string, ReadOnlyMemory<byte>)>();
        while (reader.GetNextEntry() is { } entry) {
            if (entry.Kind != OneEntryKind.File) continue;
            using Stream stream = reader.OpenEntryStream();
            files.Add((entry.Name, ReadExactly(stream, entry.Size)));
        }
        return files;
    }

    // TAR ends before its wrapper does. The checksum behind the content is only compared once a reader gets there.
    private static void ReadToEnd(Stream stream) {
        var rest = new byte[4096];
        while (stream.Read(rest) > 0) { }
    }

    private static byte[] ReadExactly(Stream stream, long length) {
        var data = new byte[length];
        stream.ReadExactly(data);
        return data;
    }

    // System.IO.Compression, SharpCompress and SharpZipLib return ZIP content without comparing it with the CRC-32 that the
    // archive records. The other libraries always compare it.
    private static byte[] CheckCrc(byte[] data, long recorded) =>
        System.IO.Hashing.Crc32.HashToUInt32(data) == (uint)recorded ? data : throw new InvalidDataException("A ZIP file does not match its CRC-32.");

    private static ArchiveWriterOptions LeaveOpen(ArchiveWriterOptions? options) {
        ArchiveWriterOptions copy = options?.Clone() ?? new ArchiveWriterOptions();
        copy.LeaveOpen = true;
        return copy;
    }
}
