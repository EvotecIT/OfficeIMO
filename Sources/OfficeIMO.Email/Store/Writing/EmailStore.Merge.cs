namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    /// <summary>
    /// Merges multiple read-only PST, OST, OLM, EMLX, or mailbox-directory sources into a new Unicode PST.
    /// Folder mapping, semantic deduplication, transient source retries, and diagnostics are handled by the
    /// reusable store engine; sources are never modified.
    /// </summary>
    public static EmailStorePstMergeReport MergeToPst(IEnumerable<EmailStoreMergeSource> sources,
        string destinationPath, EmailStorePstMergeOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        return new EmailStorePstMerger(sources, destinationPath,
            (options ?? new EmailStorePstMergeOptions()).Validated(), cancellationToken).Run();
    }
}
