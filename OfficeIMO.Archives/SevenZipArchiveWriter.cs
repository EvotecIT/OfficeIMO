using System.Text;
using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>The compression method emitted by the deterministic 7z writer.</summary>
public enum SevenZipCompressionMethod {
    /// <summary>Stores input bytes unchanged.</summary>
    Copy,
    /// <summary>Encodes independently reset 64 KiB chunks with a 64 KiB dictionary.</summary>
    Lzma2
}

/// <summary>Compression, metadata and portable path settings for a deterministic 7z archive.</summary>
public sealed class SevenZipArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>Compression for nonempty members. Defaults to Copy.</summary>
    public SevenZipCompressionMethod Compression { get; set; }
}

/// <summary>Creates single-volume 7z archives with one independent Copy or LZMA2 stream per nonempty file.</summary>
/// <remarks>Members retain their input order. Names use inline UTF-16, modification times use UTC FILETIME,
/// and each nonempty member has a CRC-32. Staged payloads are limited to 448 MiB in total and 256 MiB per member.
/// The writer supports up to 200,000 entries and 32 MiB of encoded names.</remarks>
public static class SevenZipArchiveWriter {
    private const int MaxEntries = 200_000;
    private const long MaxMemberBytes = 256L * 1024 * 1024;
    private const long MaxPayloadBytes = 448L * 1024 * 1024;
    private const long MaxNameBytes = 32L * 1024 * 1024;
    private static readonly Encoding NameEncoding = new UnicodeEncoding(false, false, true);

    /// <summary>Writes to the current position of a writable stream and leaves it open. The stream need not seek.
    /// All entry sources are staged before publication. Cancellation or I/O failure during publication can leave a prefix.</summary>
    public static void Create(Stream destination, IEnumerable<ArchiveWriteEntry> entries,
        SevenZipArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(entries);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));

        options ??= new SevenZipArchiveWriterOptions();
        SevenZipCompressionMethod method = options.Compression;
        if (method is not (SevenZipCompressionMethod.Copy or SevenZipCompressionMethod.Lzma2))
            throw new ArgumentOutOfRangeException(nameof(options.Compression));
        using var payloads = new ArchiveSpillStream();
        using var encoder = method == SevenZipCompressionMethod.Lzma2 ? new Lzma2ArchiveEncoder() : null;
        List<SevenZipWriterHeader.Member> members = Stage(entries, options, payloads, encoder, cancellationToken);
        using MemoryStream nextHeader = SevenZipWriterHeader.Create(members, method, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();

        SevenZipWriterHeader.WriteSignature(destination, payloads.Length, nextHeader);
        payloads.CopyTo(destination, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        nextHeader.WriteTo(destination);
    }

    /// <summary>Atomically writes the supplied entry sequence to a new 7z path. An existing destination causes an I/O error.</summary>
    public static void Create(string destinationPath, IEnumerable<ArchiveWriteEntry> entries,
        SevenZipArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        ArgumentNullException.ThrowIfNull(entries);
        OfficeFileCommit.Write(Path.GetFullPath(destinationPath), output => Create(output, entries, options, cancellationToken),
            cancellationToken, OfficeFileCommit.ConflictPolicy.FailIfExists);
    }

    private static List<SevenZipWriterHeader.Member> Stage(IEnumerable<ArchiveWriteEntry> entries,
        SevenZipArchiveWriterOptions options, ArchiveSpillStream payloads, Lzma2ArchiveEncoder? encoder, CancellationToken token) {
        var members = new List<SevenZipWriterHeader.Member>();
        ArchivePaths paths = options.CreatePaths();
        var buffer = new byte[Lzma2ArchiveEncoder.ChunkBytes];
        long names = 0, expanded = 0;
        token.ThrowIfCancellationRequested();
        foreach (ArchiveWriteEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(entry);
            ArchiveLimits.Check(members.Count + 1, MaxEntries, "MaxEntryCount");
            string path = entry.IsDirectory ? paths.AddDirectory(entry.Path.TrimEnd('/', '\\')) : paths.Add(entry.Path);
            byte[] name = NameEncoding.GetBytes(path);
            ArchiveLimits.Add(ref names, name.Length + 2L, MaxNameBytes, "MaxMetadataBytes");
            DateTimeOffset time = options.Resolve(entry.LastWriteTime) ?? DateTimeOffset.FromUnixTimeSeconds(0);
            long fileTime = time.UtcDateTime.ToFileTimeUtc();
            long start = payloads.Length;
            var (size, crc) = entry.IsDirectory ? (0L, 0u) : StageFile(entry, payloads, buffer, MaxPayloadBytes - expanded, encoder, token);
            expanded += size;
            members.Add(new SevenZipWriterHeader.Member(name, entry.IsDirectory, size, payloads.Length - start, crc,
                fileTime, entry.UnixExecuteBits));
        }
        return members;
    }

    private static (long Size, uint Crc) StageFile(ArchiveWriteEntry entry, Stream destination, byte[] buffer, long aggregateRemaining,
        Lzma2ArchiveEncoder? encoder, CancellationToken token) {
        long length = 0;
        if (entry.KnownLength is long known) {
            ArchiveLimits.Check(known, MaxMemberBytes, "MaxEntryBytes");
            ArchiveLimits.Check(known, aggregateRemaining, "MaxExpandedBytes");
        }

        using Stream source = entry.OpenContent();
        if (!source.CanRead) throw new ArgumentException("A readable entry stream is required.", nameof(entry));
        uint crc = OfficePngCrc32.Begin();
        int buffered = 0;
        while (true) {
            token.ThrowIfCancellationRequested();
            int count = source.Read(buffer, buffered, buffer.Length - buffered);
            if (count == 0) break;
            ArchiveLimits.Add(ref length, count, MaxMemberBytes, "MaxEntryBytes");
            ArchiveLimits.Check(length, aggregateRemaining, "MaxExpandedBytes");
            crc = OfficePngCrc32.Append(crc, buffer, buffered, count);
            if (encoder == null) destination.Write(buffer, 0, count);
            else {
                buffered += count;
                if (buffered == buffer.Length) {
                    encoder.WriteChunk(destination, buffer, buffered, token);
                    buffered = 0;
                }
            }
        }
        if (encoder != null && length != 0) {
            if (buffered != 0) encoder.WriteChunk(destination, buffer, buffered, token);
            destination.WriteByte(0); // LZMA2 end of stream.
        }
        ArchiveLimits.Check(destination.Length, MaxPayloadBytes, "MaxPackedBytes");
        return (length, OfficePngCrc32.Complete(crc));
    }
}
