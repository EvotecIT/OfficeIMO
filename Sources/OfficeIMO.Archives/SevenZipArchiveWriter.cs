using System.Text;
using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>The coder emitted by the deterministic 7z writer.</summary>
internal enum SevenZipCompressionMethod {
    /// <summary>Stores input bytes unchanged.</summary>
    Copy,
    /// <summary>Encodes LZMA2 chunks sharing the folder dictionary.</summary>
    Lzma2,
    /// <summary>Encodes one size-delimited LZMA stream per folder.</summary>
    Lzma
}

/// <summary>Compression, metadata and portable path settings for a deterministic 7z archive.</summary>
public sealed class SevenZipArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>Compression for nonempty members: <see cref="ArchiveCompression.Stored"/> (the default) or
    /// <see cref="ArchiveCompression.Lzma2"/> or <see cref="ArchiveCompression.Lzma"/>.</summary>
    public ArchiveCompression Compression { get; set; } = ArchiveCompression.Stored;
    /// <summary>Groups all nonempty files, in input order, into one folder of at most 256 MiB of decoded data.
    /// Defaults to false, which gives each nonempty file its own folder.</summary>
    public bool Solid { get; set; }
    /// <summary>Stores the archive header (names, sizes, times and attributes) LZMA-compressed, as 7-Zip does by default.
    /// The output stays deterministic. Defaults to false, which keeps the header readable without decoding.</summary>
    public bool CompressHeader { get; set; }
}

/// <summary>Creates single-volume 7z archives with independent or solid Copy, LZMA and LZMA2 streams.</summary>
/// <remarks>Members retain their input order. Names use inline UTF-16, modification times use UTC FILETIME,
/// and each nonempty member has a CRC-32. Independent streams are limited to 448 MiB of decoded data
/// and 448 MiB of packed data in total, with a 256 MiB limit per member. Solid mode limits the decoded folder to 256 MiB.
/// The writer supports up to 200,000 entries and 32 MiB of encoded names.</remarks>
internal sealed class SevenZipArchiveWriter : ArchiveWriter {
    private const int MaxEntries = 200_000;
    private const long MaxMemberBytes = SevenZipFolder.MaximumFolderBytes;
    private const long MaxPayloadBytes = 448L * 1024 * 1024;
    private const long MaxNameBytes = 32L * 1024 * 1024;
    private static readonly Encoding NameEncoding = new UnicodeEncoding(false, false, true);

    private readonly ArchiveWriteBuffer _buffer;

    /// <summary>Starts an archive at the destination's current position. Entries are collected as they are added and
    /// written by <see cref="ArchiveWriter.Finish"/> or Dispose; file content is copied when it is added.</summary>
    public SevenZipArchiveWriter(Stream destination, SevenZipArchiveWriterOptions? options = null, bool leaveOpen = false)
        : base(ArchiveFormat.SevenZip, options) {
        SevenZipArchiveWriterOptions settings = options ?? new SevenZipArchiveWriterOptions();
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) =>
            Write(output, entries, settings, settings.CompressionLevel, CancellationToken.None), (entryBytes, totalBytes) => {
                ArchiveLimits.Check(entryBytes, MaxMemberBytes, "MaxEntryBytes");
                ArchiveLimits.Check(totalBytes, settings.Solid ? SevenZipFolder.MaximumFolderBytes : MaxPayloadBytes, "MaxExpandedBytes");
            });
    }

    /// <inheritdoc />
    private protected override void AddCore(ArchiveWriteEntry entry, CancellationToken cancellationToken) => _buffer.Add(entry, cancellationToken);

    /// <inheritdoc />
    internal void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime = null) {
        ArgumentNullException.ThrowIfNull(content);
        _buffer.Add(ArchiveWriteEntry.File(path, content, lastWriteTime), default);
    }

    /// <inheritdoc />
    internal void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime = null,
        CancellationToken cancellationToken = default) => _buffer.AddFile(path, content, lastWriteTime, cancellationToken);

    /// <inheritdoc />
    internal void AddDirectory(string path, DateTimeOffset? lastWriteTime = null) =>
        _buffer.Add(ArchiveWriteEntry.Directory(path, lastWriteTime), default);

    /// <inheritdoc />
    private protected override void FinishCore() => _buffer.Finish();

    /// <inheritdoc />
    private protected override bool CoreFaulted => _buffer.Faulted;

    /// <inheritdoc />
    protected override void Dispose(bool disposing) {
        if (!disposing) return;
        try {
            FinishOnDispose();
        } finally {
            _buffer.Dispose();
        }
    }

    private static void Write(Stream destination, IEnumerable<ArchiveWriteEntry> entries, SevenZipArchiveWriterOptions options,
        ArchiveCompressionLevel level, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(entries);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));

        SevenZipCompressionMethod method = options.Compression switch {
            ArchiveCompression.Stored => SevenZipCompressionMethod.Copy,
            ArchiveCompression.Lzma2 => SevenZipCompressionMethod.Lzma2,
            ArchiveCompression.Lzma => SevenZipCompressionMethod.Lzma,
            _ => throw new ArgumentOutOfRangeException(nameof(options), "7z writing supports Stored, Lzma and Lzma2 compression.")
        };
        using var payloads = new ArchiveSpillStream();
        using var encoder = method != SevenZipCompressionMethod.Copy
            ? new LzmaArchiveEncoder(level, lzma1: method == SevenZipCompressionMethod.Lzma) : null;
        var (members, solidFolder) = Stage(entries, options, payloads, encoder, cancellationToken);
        using MemoryStream plainHeader = SevenZipWriterHeader.Create(members, method, encoder, solidFolder, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        int headerDictionary = 0;
        using MemoryStream? codedHeader = options.CompressHeader && plainHeader.Length != 0
            ? EncodeHeader(plainHeader, out headerDictionary, cancellationToken) : null;
        using MemoryStream? encodedHeader = codedHeader == null ? null : SevenZipWriterHeader.CreateEncoded(payloads.Length,
            codedHeader.Length, plainHeader.Length, OfficeCrc32.Compute(plainHeader.GetBuffer(), 0, (int)plainHeader.Length),
            headerDictionary);
        MemoryStream nextHeader = encodedHeader ?? plainHeader;

        SevenZipWriterHeader.WriteSignature(destination, payloads.Length + (codedHeader?.Length ?? 0), nextHeader);
        payloads.CopyTo(destination, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        codedHeader?.WriteTo(destination);
        nextHeader.WriteTo(destination);
    }

    /// <summary>Codes the plain header as one size-delimited LZMA stream. The level is fixed, independent of the payload
    /// level: headers are small and their gain comes from repeated name prefixes, which a 1 MiB dictionary covers.</summary>
    private static MemoryStream EncodeHeader(MemoryStream plain, out int dictionaryBytes, CancellationToken token) {
        var output = new MemoryStream();
        using var encoder = new LzmaArchiveEncoder(ArchiveCompressionLevel.Fast, lzma1: true);
        dictionaryBytes = encoder.DictionaryBytes;
        byte[] bytes = plain.GetBuffer();
        var chunk = new byte[encoder.ChunkBytes];
        for (int offset = 0; offset < plain.Length; offset += chunk.Length) {
            int count = (int)Math.Min(chunk.Length, plain.Length - offset);
            Buffer.BlockCopy(bytes, offset, chunk, 0, count);
            encoder.WriteChunk(output, chunk, count, token);
        }
        encoder.Finish(output);
        return output;
    }

    private static (List<SevenZipWriterHeader.Member> Members, SevenZipWriterHeader.SolidFolder? SolidFolder) Stage(
        IEnumerable<ArchiveWriteEntry> entries,
        SevenZipArchiveWriterOptions options, ArchiveSpillStream payloads, LzmaArchiveEncoder? encoder, CancellationToken token) {
        var members = new List<SevenZipWriterHeader.Member>();
        ArchivePaths paths = options.CreatePaths();
        var buffer = new byte[encoder?.ChunkBytes ?? 64 * 1024];
        bool solid = options.Solid;
        long expandedLimit = solid ? SevenZipFolder.MaximumFolderBytes : MaxPayloadBytes;
        long names = 0, expanded = 0;
        int buffered = 0;
        uint folderCrc = OfficeCrc32.Begin();
        token.ThrowIfCancellationRequested();
        foreach (ArchiveWriteEntry item in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(item);
            if (item.Kind == ArchiveEntryKind.HardLink) item.ThrowIfLink("7z");
            // A symbolic link is a file whose content is the target text and whose Unix type says link, as p7zip writes it.
            ArchiveWriteEntry entry = item.Kind == ArchiveEntryKind.SymbolicLink
                ? item.WithContent(() => new MemoryStream(Encoding.UTF8.GetBytes(item.LinkTarget!), writable: false)) : item;
            ArchiveLimits.Check(members.Count + 1, MaxEntries, "MaxEntryCount");
            string path = entry.IsDirectory ? paths.AddDirectory(entry.Path.TrimEnd('/', '\\')) : paths.Add(entry.Path);
            byte[] name = NameEncoding.GetBytes(path);
            ArchiveLimits.Add(ref names, name.Length + 2L, MaxNameBytes, "MaxMetadataBytes");
            DateTimeOffset time = options.Resolve(entry.LastWriteTime) ?? DateTimeOffset.FromUnixTimeSeconds(0);
            long fileTime = time.UtcDateTime.ToFileTimeUtc();
            long start = payloads.Length;
            var (size, crc) = entry.IsDirectory ? (0L, 0u) :
                StageFile(entry, payloads, buffer, expandedLimit - expanded, encoder, solid, ref buffered, ref folderCrc, token);
            if (!solid && encoder != null && size != 0)
                FinishFolder(payloads, encoder, buffer, ref buffered, token);
            ArchiveLimits.Check(payloads.Length, MaxPayloadBytes, "MaxPackedBytes");
            expanded += size;
            members.Add(new SevenZipWriterHeader.Member(name, entry.IsDirectory, size, solid ? 0 : payloads.Length - start, crc,
                fileTime, Attributes(entry)));
        }
        if (!solid || expanded == 0) return (members, null);
        if (encoder != null) FinishFolder(payloads, encoder, buffer, ref buffered, token);
        ArchiveLimits.Check(payloads.Length, MaxPayloadBytes, "MaxPackedBytes");
        uint decodedCrc = OfficeCrc32.Complete(folderCrc);
        uint packedCrc = encoder == null ? decodedCrc : ComputePackedCrc(payloads, buffer, token);
        return (members, new SevenZipWriterHeader.SolidFolder(expanded, payloads.Length, decodedCrc, packedCrc));
    }

    /// <summary>Windows attributes in the low word, with the Unix extension flag (0x8000) and the Unix type and mode above.</summary>
    private static uint Attributes(ArchiveWriteEntry entry) {
        int type = entry.Kind switch { ArchiveEntryKind.Directory => 0x4000, ArchiveEntryKind.SymbolicLink => 0xA000, _ => 0x8000 };
        uint windows = entry.IsDirectory ? 0x10u : 0x20u;
        return (uint)(type | entry.Mode) << 16 | 0x8000u | windows;
    }

    private static (long Size, uint Crc) StageFile(ArchiveWriteEntry entry, Stream destination, byte[] buffer, long aggregateRemaining,
        LzmaArchiveEncoder? encoder, bool solid, ref int buffered, ref uint folderCrc, CancellationToken token) {
        long length = 0;
        if (entry.KnownLength is long known) {
            ArchiveLimits.Check(known, MaxMemberBytes, "MaxEntryBytes");
            ArchiveLimits.Check(known, aggregateRemaining, "MaxExpandedBytes");
        }

        using Stream source = entry.OpenContent();
        if (!source.CanRead) throw new ArgumentException("A readable entry stream is required.", nameof(entry));
        uint crc = OfficeCrc32.Begin();
        while (true) {
            token.ThrowIfCancellationRequested();
            int count = source.Read(buffer, buffered, buffer.Length - buffered);
            if (count == 0) break;
            ArchiveLimits.Add(ref length, count, MaxMemberBytes, "MaxEntryBytes");
            ArchiveLimits.Check(length, aggregateRemaining, "MaxExpandedBytes");
            crc = OfficeCrc32.Append(crc, buffer, buffered, count);
            if (solid) folderCrc = OfficeCrc32.Append(folderCrc, buffer, buffered, count);
            if (encoder == null) destination.Write(buffer, 0, count);
            else {
                buffered += count;
                if (buffered == buffer.Length) {
                    encoder.WriteChunk(destination, buffer, buffered, token);
                    buffered = 0;
                }
            }
        }
        return (length, OfficeCrc32.Complete(crc));
    }

    private static void FinishFolder(Stream destination, LzmaArchiveEncoder encoder, byte[] buffer, ref int buffered,
        CancellationToken token) {
        if (buffered != 0) encoder.WriteChunk(destination, buffer, buffered, token);
        encoder.Finish(destination);
        buffered = 0;
    }

    private static uint ComputePackedCrc(ArchiveSpillStream payloads, byte[] buffer, CancellationToken token) {
        long position = payloads.Position;
        payloads.Position = 0;
        try {
            uint crc = OfficeCrc32.Begin();
            while (true) {
                token.ThrowIfCancellationRequested();
                int count = payloads.Read(buffer, 0, buffer.Length);
                if (count == 0) return OfficeCrc32.Complete(crc);
                crc = OfficeCrc32.Append(crc, buffer, 0, count);
            }
        } finally {
            payloads.Position = position;
        }
    }
}
