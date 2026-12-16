namespace OfficeIMO.Email.Store;

/// <summary>Detects and reads supported mailbox-store artifacts without native or third-party parser dependencies.</summary>
public sealed class EmailStoreReader {
    private readonly EmailStoreReaderOptions _options;

    /// <summary>Creates a reader with bounded defaults.</summary>
    public EmailStoreReader(EmailStoreReaderOptions? options = null) {
        _options = (options ?? EmailStoreReaderOptions.Defaults).Validated();
    }

    /// <summary>Detects a store format from a bounded header.</summary>
    public static EmailStoreFormat DetectFormat(string path) {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) return EmailStoreFormat.MailboxDirectory;
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read)) {
            EmailStoreFormat format = DetectFormat(stream, Path.GetFileName(path), out bool isDbxCatalog);
            return isDbxCatalog && DbxDatabase.IsCatalogFileName(path) ? EmailStoreFormat.Dbx : format;
        }
    }

    /// <summary>Detects a store format without changing a seekable stream's position.</summary>
    public static EmailStoreFormat DetectFormat(Stream stream, string? sourceName = null) =>
        DetectFormat(stream, sourceName, out _);

    internal static EmailStoreFormat DetectFormat(Stream stream, string? sourceName, out bool isDbxCatalog) {
        isDbxCatalog = false;
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The source stream must be readable.", nameof(stream));

        long position = stream.CanSeek ? stream.Position : 0;
        var header = new byte[24];
        int count = 0;
        try {
            if (stream.CanSeek) stream.Position = 0;
            while (count < header.Length) {
                int read = stream.Read(header, count, header.Length - count);
                if (read == 0) break;
                count += read;
            }
        } finally {
            if (stream.CanSeek) stream.Position = position;
        }

        if (count >= 12 && header[0] == 0x21 && header[1] == 0x42 && header[2] == 0x44 && header[3] == 0x4E) {
            if (header[8] == 0x53 && header[9] == 0x4F) return EmailStoreFormat.Ost;
            if (header[8] == 0x53 && header[9] == 0x4D) return EmailStoreFormat.Pst;
        }

        if (DbxDatabase.HasSignature(header, count)) return EmailStoreFormat.Dbx;
        isDbxCatalog = DbxDatabase.HasSignature(header, count, folderDatabase: true);
        if (isDbxCatalog) return EmailStoreFormat.Unknown;

        string extension = Path.GetExtension(sourceName ?? string.Empty);
        if (string.Equals(extension, ".olm", StringComparison.OrdinalIgnoreCase) &&
            count >= 4 && header[0] == 0x50 && header[1] == 0x4B) return EmailStoreFormat.Olm;
        if (string.Equals(extension, ".emlx", StringComparison.OrdinalIgnoreCase)) return EmailStoreFormat.Emlx;
        int mboxOffset = count >= 3 && header[0] == 0xEF && header[1] == 0xBB && header[2] == 0xBF
            ? 3
            : 0;
        if (string.Equals(extension, ".mbox", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(extension, ".mbx", StringComparison.OrdinalIgnoreCase) ||
            count - mboxOffset >= 5 && header[mboxOffset] == (byte)'F' &&
            header[mboxOffset + 1] == (byte)'r' && header[mboxOffset + 2] == (byte)'o' &&
            header[mboxOffset + 3] == (byte)'m' && header[mboxOffset + 4] == (byte)' ') {
            return EmailStoreFormat.Mbox;
        }
        return EmailStoreFormat.Unknown;
    }

    /// <summary>Reads a file while keeping random-access parsing off the large-object heap.</summary>
    public EmailStoreReadResult Read(string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        using (EmailStoreSession session = EmailStoreSession.Open(path, _options, cancellationToken)) {
            return session.ReadAll(cancellationToken);
        }
    }

    /// <summary>
    /// Reads a seekable stream and leaves it open. <see cref="EmailStoreReaderOptions.SourceName"/> names the source when the
    /// format follows from the file name.
    /// </summary>
    public EmailStoreReadResult Read(Stream stream, CancellationToken cancellationToken = default) =>
        Read(stream, _options.SourceName, cancellationToken);

    internal EmailStoreReadResult Read(Stream stream, string? sourceName,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        if (!stream.CanRead || !stream.CanSeek) {
            throw new ArgumentException("Email-store streams must be readable and seekable.", nameof(stream));
        }
        using (EmailStoreSession session = EmailStoreSession.Open(
            stream, sourceName, _options, leaveOpen: true, cancellationToken)) {
            return session.ReadAll(cancellationToken);
        }
    }

    /// <summary>Detects a damaged DBX or OLM file and exports the readable items and their provenance.</summary>
    /// <param name="sourcePath">Path to the damaged store.</param>
    /// <param name="destinationDirectory">Directory for recovered items and their manifest.</param>
    /// <param name="options">Salvage options. When omitted, uses this reader's source bounds.</param>
    /// <param name="cancellationToken">Cancels recovery.</param>
    /// <returns>The recovered items, source damage, and export outcomes.</returns>
    public EmailStoreSalvageReport ExportRecoverableItemsToDirectory(string sourcePath,
        string destinationDirectory, EmailStoreSalvageOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read,
            64 * 1024, FileOptions.RandomAccess);
        return ExportRecoverableItemsToDirectory(source, destinationDirectory, options,
            Path.GetFileName(sourcePath), cancellationToken);
    }

    /// <summary>Exports readable items from a damaged DBX or OLM stream and restores the stream position.</summary>
    /// <param name="source">Readable, seekable stream that stays open and must remain unchanged during recovery.</param>
    /// <param name="destinationDirectory">Directory for recovered items and their manifest.</param>
    /// <param name="options">Salvage options. When omitted, uses this reader's source bounds.</param>
    /// <param name="sourceName">Source name. Use a .dbx or .olm extension when the header cannot identify the format.</param>
    /// <param name="cancellationToken">Cancels recovery.</param>
    /// <returns>The recovered items, source damage, and export outcomes.</returns>
    public EmailStoreSalvageReport ExportRecoverableItemsToDirectory(Stream source,
        string destinationDirectory, EmailStoreSalvageOptions? options = null,
        string? sourceName = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        if (!source.CanRead || !source.CanSeek)
            throw new ArgumentException("Salvage requires a readable, seekable source stream.", nameof(source));
        cancellationToken.ThrowIfCancellationRequested();

        sourceName ??= (source as FileStream)?.Name;
        string extension = Path.GetExtension(sourceName ?? string.Empty);
        EmailStoreFormat format = DetectFormat(source, sourceName, out bool isDbxCatalog);
        if (format == EmailStoreFormat.Unknown && !isDbxCatalog) {
            if (string.Equals(extension, ".dbx", StringComparison.OrdinalIgnoreCase)) format = EmailStoreFormat.Dbx;
            if (string.Equals(extension, ".olm", StringComparison.OrdinalIgnoreCase)) format = EmailStoreFormat.Olm;
        }

        var effective = options ?? new EmailStoreSalvageOptions { ReaderOptions = _options };
        return format switch {
            EmailStoreFormat.Dbx => EmailStoreSalvage.RecoverDbxToDirectory(source, sourceName, destinationDirectory,
                effective, cancellationToken),
            EmailStoreFormat.Olm => EmailStoreSalvage.RecoverOlmToDirectory(source, sourceName, destinationDirectory,
                effective, cancellationToken),
            _ => throw new NotSupportedException("Salvage export supports Outlook Express message DBX and Outlook for Mac OLM stores.")
        };
    }
}
