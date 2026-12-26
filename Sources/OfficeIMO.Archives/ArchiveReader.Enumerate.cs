using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Enumerates an archive's members in stored order, reading the stream forward from its current position.
    /// A plain TAR stream is read as it arrives: only the current header is held, and each member's content is available
    /// until the enumeration moves on, so archives of any size stream in bounded memory. Every other supported format,
    /// compressed TAR included, is first staged in private storage (memory up to 64 MiB, then a temporary file) within
    /// <see cref="ArchiveReaderOptions.MaxInputBytes"/>, then enumerated through <see cref="Open(Stream, ArchiveReaderOptions?, CancellationToken)"/>.
    /// Set <see cref="ArchiveReaderOptions.ReadZipForward"/> to read a ZIP as it arrives too, one member at a time.
    /// The stream stays open. Sparse TAR members are refused on the streaming path.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The input is malformed or inconsistent.</exception>
    /// <exception cref="NotSupportedException">The input uses an unsupported container or metadata profile.</exception>
    public static IEnumerable<ArchiveStreamEntry> Enumerate(Stream source, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead) throw new ArgumentException("A readable stream is required.", nameof(source));
        return EnumerateCore(source, options ?? new ArchiveReaderOptions(), cancellationToken);
    }

    private static IEnumerable<ArchiveStreamEntry> EnumerateCore(Stream source, ArchiveReaderOptions options, CancellationToken token) {
        var prefix = new byte[512];
        int length = 0;
        while (length < prefix.Length) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(prefix, length, prefix.Length - length);
            if (read == 0) break;
            length += read;
        }
        // A valid TAR header selects the forward path, as it does in Open, even when the first name looks like codec magic.
        if (OfficeTarFormat.IsHeader(prefix, length)) {
            ArchiveLimits limits = CreateLimits(options);
            return EnumerateTar(new ArchiveForwardStream(source, prefix, length, options.MaxInputBytes, limits.Operation), limits, token);
        }
        if (options.ReadZipForward && ZipForwardReader.StartsMember(prefix, length)
            && StreamCodecs.FormatFromSourceName(options.SourceName) == null) {
            ArchiveLimits limits = CreateLimits(options);
            return EnumerateZip(new ArchiveForwardStream(source, prefix, length, options.MaxInputBytes, limits.Operation), limits, token);
        }
        // Open snapshots the replayed prefix and the rest of the stream, charging the shared input allowance as it reads.
        return EnumerateStaged(new ArchiveForwardStream(source, prefix, length, options.MaxInputBytes), options, token);
    }

    private static IEnumerable<ArchiveStreamEntry> EnumerateTar(ArchiveForwardStream input, ArchiveLimits limits,
        CancellationToken token) {
        bool deferEntrySize = limits.DeferSizeLimitsUntilRead;
        var headers = new TarArchiveContent.TarHeaderReader(input, limits, checkEntrySize: !deferEntrySize);
        long expanded = 0, work = 0;
        while (headers.Next(token) is { } member) {
            if (member.Kind == ArchiveEntryKind.File)
                ArchiveLimits.Add(ref expanded, member.Length, limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes));
            ArchiveEntry entry = TarEntry(member.Ordinal, member.Name, member.Length, member.Kind, member.LastWriteTime,
                member.LinkTarget, member.Mode, member.BodySize, owner: member.Owner);
            var item = new ArchiveStreamEntry(entry, _ => {
                // Listing selects nothing; opening a member admits its payload like OpenRead on a staged reader.
                limits.CheckEntry(member.Length);
                ArchiveLimits.Add(ref work, member.Length, limits.DecompressionWork.MaxBytes,
                    nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes));
                limits.Operation.ReserveRead(member.Length, member.Length, member.Length);
                return input.OpenWindow(member.DataOffset, member.Length);
            });
            yield return item;
            item.Retire();
        }
    }

    private static IEnumerable<ArchiveStreamEntry> EnumerateZip(ArchiveForwardStream input, ArchiveLimits limits, CancellationToken token) {
        using var members = new ZipForwardReader(input, limits);
        while (members.Next(token) is { } entry) {
            var item = new ArchiveStreamEntry(entry, members.OpenRead, () => members.DirectoryChecked);
            // The member's data goes with this enumerator, also when the caller stops early.
            try { yield return item; } finally { item.Retire(); }
        }
    }

    private static IEnumerable<ArchiveStreamEntry> EnumerateStaged(Stream source, ArchiveReaderOptions options, CancellationToken token) {
        using ArchiveReader reader = Open(source, options, token);
        foreach (ArchiveEntry entry in reader.Entries) {
            var item = new ArchiveStreamEntry(entry, openToken => reader.OpenRead(entry.Ordinal, openToken));
            yield return item;
            item.Retire();
        }
    }
}
