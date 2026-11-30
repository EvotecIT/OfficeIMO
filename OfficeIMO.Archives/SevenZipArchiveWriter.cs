using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>Metadata and portable path settings for a deterministic 7z archive.</summary>
public sealed class SevenZipArchiveWriterOptions : ArchiveWriterOptions {
}

/// <summary>Creates single-volume 7z archives with one independent Copy stream per nonempty file.</summary>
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
        using var payloads = new ArchiveSpillStream();
        List<SevenZipWriterHeader.Member> members = Stage(entries, options, payloads, cancellationToken);
        using MemoryStream nextHeader = SevenZipWriterHeader.Create(members, cancellationToken);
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
        SevenZipArchiveWriterOptions options, ArchiveSpillStream payloads, CancellationToken token) {
        var members = new List<SevenZipWriterHeader.Member>();
        ArchivePaths paths = options.CreatePaths();
        var buffer = new byte[64 * 1024];
        long names = 0;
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
            uint crc = entry.IsDirectory ? 0 : StageFile(entry, payloads, buffer, token);
            members.Add(new SevenZipWriterHeader.Member(name, entry.IsDirectory, payloads.Length - start, crc,
                fileTime, entry.UnixExecuteBits));
        }
        return members;
    }

    private static uint StageFile(ArchiveWriteEntry entry, Stream destination, byte[] buffer, CancellationToken token) {
        long previous = destination.Length;
        long length = 0;
        long aggregateRemaining = MaxPayloadBytes - previous;
        if (entry.KnownLength is long known) {
            ArchiveLimits.Check(known, MaxMemberBytes, "MaxEntryBytes");
            ArchiveLimits.Check(known, aggregateRemaining, "MaxExpandedBytes");
        }

        using Stream source = entry.OpenContent();
        if (!source.CanRead) throw new ArgumentException("A readable entry stream is required.", nameof(entry));
        uint crc = OfficePngCrc32.Begin();
        while (true) {
            token.ThrowIfCancellationRequested();
            int count = source.Read(buffer, 0, buffer.Length);
            if (count == 0) return OfficePngCrc32.Complete(crc);
            ArchiveLimits.Add(ref length, count, MaxMemberBytes, "MaxEntryBytes");
            ArchiveLimits.Check(length, aggregateRemaining, "MaxExpandedBytes");
            crc = OfficePngCrc32.Append(crc, buffer, 0, count);
            destination.Write(buffer, 0, count);
        }
    }
}
