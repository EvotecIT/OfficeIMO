namespace OfficeIMO.Reader;

public sealed partial class OfficeDocumentReader {
    /// <summary>
    /// Expands files and folders using this reader's registered extensions.
    /// </summary>
    /// <remarks>
    /// Explicit file paths are returned as supplied so callers receive a normal read error for missing or unsupported
    /// files. Folder contents are filtered to registered or explicitly requested extensions. Directory traversal uses
    /// <see cref="ReaderFolderOptions"/> for recursion, ordering, reparse-point handling, and per-folder limits.
    /// Paths end without a notice when a folder reaches a <see cref="ReaderFolderOptions.MaxFiles"/> that you set; use
    /// <see cref="EnumerateDocumentPathOutcomes"/> to learn what was left out.
    /// </remarks>
    public IEnumerable<string> EnumerateDocumentPaths(
        IEnumerable<string> paths,
        ReaderFolderOptions? folderOptions = null,
        CancellationToken cancellationToken = default) {
        folderOptions ??= _defaultReadOptions.FolderOptions;
        return Scope(DocumentReaderEngine.EnumerateDocumentPaths(paths, folderOptions, cancellationToken));
    }

    /// <summary>
    /// Discovers the registered documents in a folder and reports rejected entries and incomplete traversal.
    /// </summary>
    /// <remarks>
    /// A ready outcome is a discovery result, before loading or validation. A file or traversal limit may end
    /// discovery before all entries are seen. Bundle lengths are measured only when a total byte budget is supplied.
    /// </remarks>
    public IEnumerable<ReaderDocumentPathOutcome> EnumerateDocumentPathOutcomes(
        string rootPath,
        ReaderFolderOptions? folderOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(rootPath);
        if (!Directory.Exists(rootPath)) throw new DirectoryNotFoundException($"Directory '{rootPath}' does not exist.");
        folderOptions ??= _defaultReadOptions.FolderOptions;
        return Scope(DocumentReaderEngine.EnumerateDocumentPathOutcomes(new[] { rootPath }, folderOptions, true, cancellationToken));
    }
}
