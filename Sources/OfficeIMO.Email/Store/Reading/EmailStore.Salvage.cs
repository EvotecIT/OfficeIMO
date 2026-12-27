namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    /// <summary>
    /// Exports the readable items of a damaged Outlook Express DBX or Outlook for Mac OLM file that <see cref="Open(string, EmailStoreReaderOptions?, CancellationToken)"/>
    /// rejects or opens only in part. The source is never modified.
    /// </summary>
    /// <param name="path">Path to the damaged store. Its extension selects the format when the header is damaged too.</param>
    /// <param name="destinationDirectory">Directory for the recovered items and their manifest.</param>
    /// <param name="options">Salvage options, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels recovery.</param>
    /// <returns>The recovered items, source damage, and export outcomes.</returns>
    /// <remarks>
    /// A DBX database is scanned for message records and linked fragments without its index, and a broken chain gives a partial
    /// message. An OLM archive is read through its central directory or, when that is damaged, its local entry headers.
    /// </remarks>
    public static EmailStoreSalvageReport Salvage(string path, string destinationDirectory,
        EmailStoreSalvageOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read,
            64 * 1024, FileOptions.RandomAccess);
        return SalvageCore(source, Path.GetFileName(path), destinationDirectory, options, cancellationToken);
    }

    /// <summary>Exports the readable items of a damaged DBX or OLM stream, which stays open at its original position.</summary>
    /// <param name="stream">Readable, seekable stream that must not change during recovery.</param>
    /// <param name="destinationDirectory">Directory for the recovered items and their manifest.</param>
    /// <param name="options">Salvage options, or null for the defaults. Set <see cref="EmailStoreReaderOptions.SourceName"/> of the
    /// reader options to a name that ends in .dbx or .olm when the header cannot identify the format.</param>
    /// <param name="cancellationToken">Cancels recovery.</param>
    /// <returns>The recovered items, source damage, and export outcomes.</returns>
    public static EmailStoreSalvageReport Salvage(Stream stream, string destinationDirectory,
        EmailStoreSalvageOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        return SalvageCore(stream, options?.ReaderOptions?.SourceName ?? (stream as FileStream)?.Name, destinationDirectory,
            options, cancellationToken);
    }

    private static EmailStoreSalvageReport SalvageCore(Stream source, string? sourceName, string destinationDirectory,
        EmailStoreSalvageOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        if (!source.CanRead || !source.CanSeek)
            throw new ArgumentException("Salvage requires a readable, seekable source stream.", nameof(source));
        cancellationToken.ThrowIfCancellationRequested();
        EmailStoreFormat format = DetectFormat(source, sourceName, out bool isDbxCatalog);
        // The header of a damaged file can be gone or look like another format. Its name still says what it was.
        if (format is not (EmailStoreFormat.Dbx or EmailStoreFormat.Olm) && !isDbxCatalog) {
            string extension = Path.GetExtension(sourceName ?? string.Empty);
            if (string.Equals(extension, ".dbx", StringComparison.OrdinalIgnoreCase)) format = EmailStoreFormat.Dbx;
            if (string.Equals(extension, ".olm", StringComparison.OrdinalIgnoreCase)) format = EmailStoreFormat.Olm;
        }
        if (format is not (EmailStoreFormat.Dbx or EmailStoreFormat.Olm))
            throw new NotSupportedException("Salvage export supports Outlook Express message DBX and Outlook for Mac OLM stores.");
        return EmailStoreSalvage.Recover(source, sourceName, (source as FileStream)?.Name, destinationDirectory, options, format,
            cancellationToken);
    }
}
