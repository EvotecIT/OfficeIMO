namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    /// <summary>Detects a store format from a bounded header.</summary>
    public static EmailStoreFormat DetectFormat(string path) => DetectFormat(path, open: null);

    internal static EmailStoreFormat DetectFormat(string path, Func<string, FileStream>? open) {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) return EmailStoreFormat.MailboxDirectory;
        using (FileStream stream = open?.Invoke(path) ?? new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read)) {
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

        if (NsfDatabase.HasSignature(header, count)) return EmailStoreFormat.Nsf;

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
        return ZimbraArchive.IsMatch(stream, header, count, sourceName) ? EmailStoreFormat.ZimbraTgz : EmailStoreFormat.Unknown;
    }

    /// <summary>Reads every item of a store file into memory.</summary>
    internal static EmailStoreReadResult ReadAll(string path, EmailStoreReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        using EmailStore store = Open(path, options, cancellationToken);
        return store.ReadAll(cancellationToken);
    }

    /// <summary>Reads every item of a store stream into memory and leaves the stream open.</summary>
    internal static EmailStoreReadResult ReadAll(Stream stream, string? sourceName, EmailStoreReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        using EmailStore store = Open(stream, sourceName, options, leaveOpen: true, cancellationToken);
        return store.ReadAll(cancellationToken);
    }
}
