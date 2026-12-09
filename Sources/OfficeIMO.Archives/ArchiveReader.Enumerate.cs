namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Enumerates an archive's members in stored order, reading the stream forward from its current position.
    /// A plain TAR stream is read as it arrives: only the current header is held, and each member's content is available
    /// until the enumeration moves on, so archives of any size stream in bounded memory. Every other supported format,
    /// compressed TAR included, is first staged in private storage (memory up to 8 MiB, then a temporary file) within
    /// <see cref="ArchiveReaderOptions.MaxInputBytes"/>, then enumerated through <see cref="Open(Stream, ArchiveReaderOptions?, CancellationToken)"/>.
    /// The stream stays open. Sparse TAR members are refused on the streaming path.</summary>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="ArchiveCorruptionException">The input is malformed or inconsistent.</exception>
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
        bool plainTar = TarArchiveContent.IsHeader(prefix, length) && StreamCodecs.Detect(prefix, length) == StreamCodec.None;
        if (plainTar) return EnumerateTar(new ArchiveForwardStream(source, prefix, length, options.MaxInputBytes), options, token);
        return EnumerateStaged(source, prefix, length, options, token);
    }

    private static IEnumerable<ArchiveStreamEntry> EnumerateTar(ArchiveForwardStream input, ArchiveReaderOptions options,
        CancellationToken token) {
        ArchiveLimits limits = CreateLimits(options);
        limits.Operation.AdmitInput(0);
        var headers = new TarArchiveContent.TarHeaderReader(input, limits);
        long expanded = 0;
        while (headers.Next(token) is { } member) {
            if (member.Kind == ArchiveEntryKind.File)
                ArchiveLimits.Add(ref expanded, member.Length, limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes));
            ArchiveEntry entry = TarEntry(member.Ordinal, member.Name, member.Length, member.Kind, member.LastWriteTime,
                member.LinkTarget, member.Mode, member.BodySize);
            var item = new ArchiveStreamEntry(entry, _ => input.OpenWindow(member.DataOffset, member.Length));
            yield return item;
            item.Retire();
        }
    }

    private static IEnumerable<ArchiveStreamEntry> EnumerateStaged(Stream source, byte[] prefix, int length,
        ArchiveReaderOptions options, CancellationToken token) {
        using var staged = new ArchiveSpillStream();
        if (length > options.MaxInputBytes) throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxInputBytes), options.MaxInputBytes);
        staged.Write(prefix, 0, length);
        var buffer = new byte[81920];
        int read;
        while ((read = source.Read(buffer, 0, buffer.Length)) > 0) {
            token.ThrowIfCancellationRequested();
            if (staged.Length + read > options.MaxInputBytes)
                throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxInputBytes), options.MaxInputBytes);
            staged.Write(buffer, 0, read);
        }
        staged.Position = 0;
        using ArchiveReader reader = Open(staged, options, token);
        foreach (ArchiveEntry entry in reader.Entries) {
            var item = new ArchiveStreamEntry(entry, openToken => reader.OpenRead(entry.Ordinal, openToken));
            yield return item;
            item.Retire();
        }
    }
}
