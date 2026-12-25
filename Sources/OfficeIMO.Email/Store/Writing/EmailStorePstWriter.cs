using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Incrementally creates a new dependency-free Unicode PST. Source PST/OST files are never modified.
/// </summary>
public sealed class EmailStorePstWriter : IDisposable {
    private readonly PstStoreWriterCore _core;
    private bool _completed;
    private bool _disposed;

    private EmailStorePstWriter(string destinationPath, EmailStorePstWriterOptions options) {
        _core = new PstStoreWriterCore(destinationPath, options);
    }

    private EmailStorePstWriter(PstStoreWriterCore core) {
        _core = core;
    }

    /// <summary>Creates a writer targeting a new PST path.</summary>
    public static EmailStorePstWriter Create(string path,
        EmailStorePstWriterOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return new EmailStorePstWriter(path, EmailStorePstWriterOptions.Snapshot(options));
    }

    /// <summary>Resumes a writer from its last integrity-checked durable checkpoint.</summary>
    public static EmailStorePstWriter Resume(string checkpointPath,
        IProgress<OfficeProgress>? progress = null) {
        return Resume(checkpointPath, out _, progress);
    }

    /// <summary>Resumes a writer and returns caller state committed atomically with the writer checkpoint.</summary>
    public static EmailStorePstWriter Resume(string checkpointPath, out byte[]? applicationState,
        IProgress<OfficeProgress>? progress = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(checkpointPath);
        return new EmailStorePstWriter(PstStoreWriterCore.Resume(checkpointPath, progress,
            out applicationState));
    }

    /// <summary>
    /// Deletes a checkpoint of this writer or of <see cref="EmailStore.SaveAsPst"/>, with the working files and the verification
    /// journal that belong to it. A missing checkpoint is a no-op. A checkpoint written by an earlier version can be deleted
    /// even though it cannot be resumed.
    /// </summary>
    public static void DeleteCheckpoint(string checkpointPath) {
        ArgumentException.ThrowIfNullOrWhiteSpace(checkpointPath);
        string fullPath = Path.GetFullPath(checkpointPath);
        if (!PstStoreWriterCore.TryReadCheckpointApplicationState(fullPath, out byte[]? applicationState)) return;
        if (applicationState != null && PstConversionCheckpointState.IsMigrationState(applicationState) &&
            PstConversionCheckpointState.ReadMappingPath(applicationState) is { } mappingPath) {
            string expectedPath = string.Concat(fullPath, ".verify-map");
            if (!EmailStorePathIdentity.AreEquivalent(mappingPath, expectedPath))
                throw new InvalidDataException("The migration verification journal path is inconsistent.");
            File.Delete(expectedPath);
        }
        PstStoreWriterCore.DeleteCheckpoint(fullPath);
    }

    /// <summary>Returns whether a user-created folder can receive this standard EntryID-backed role.</summary>
    public static bool CanAssignSpecialFolderKind(EmailStoreSpecialFolderKind specialFolderKind) =>
        PstStoreWriterCore.CanAssignUserSpecialFolder(specialFolderKind);

    /// <summary>Configured durable checkpoint path, or null when resumability is disabled.</summary>
    public string? CheckpointPath {
        get { ThrowIfUnavailable(); return _core.CheckpointPath; }
    }

    /// <summary>
    /// Upper bound, in bytes, of the PST file <see cref="Complete"/> would produce now. It counts the working file and
    /// the folder tables, indexes and allocation maps written when the file is completed, and only grows as items and
    /// folders are added.
    /// </summary>
    /// <remarks>
    /// The writer keeps this at or below <see cref="OfficeOutputOptions.MaxOutputBytes"/>. An item or folder that would
    /// take it past the limit is taken back and the add throws <see cref="OfficeLimitExceededException"/>; the writer
    /// stays usable, so the caller can complete this file and continue in a new one. The limit has to leave room for
    /// an empty PST, about 272 KB; below that every add and <see cref="Complete"/> throw.
    /// </remarks>
    public long ProjectedLength {
        get { ThrowIfUnavailable(); return _core.ProjectedLength; }
    }

    /// <summary>Identifier of the mandatory Top of Personal Folders container.</summary>
    public EmailStoreFolderId RootFolderId {
        get { ThrowIfUnavailable(); return new EmailStoreFolderId(_core.RootFolderId); }
    }

    internal string DeletedItemsFolderId {
        get { ThrowIfUnavailable(); return _core.DeletedItemsFolderId; }
    }

    internal EmailStoreFolderId SearchRootFolderId {
        get { ThrowIfUnavailable(); return new EmailStoreFolderId(_core.SearchRootFolderId); }
    }

    internal EmailStoreFolderId MessageStoreRootFolderId {
        get { ThrowIfUnavailable(); return new EmailStoreFolderId(_core.MessageStoreRootFolderId); }
    }

    internal string SpamSearchFolderId {
        get { ThrowIfUnavailable(); return _core.SpamSearchFolderId; }
    }

    internal void SuppressWriterOwnedSpamSearchFolder() {
        ThrowIfUnavailable();
        _core.SuppressWriterOwnedSpamSearchFolder();
    }

    internal void ConfigureFolderMetadata(string folderId, string name, string? containerClass) {
        ThrowIfUnavailable();
        _core.ConfigureFolderMetadata(folderId, name, containerClass);
    }

    internal bool TryConfigureFolderRole(string folderId, EmailStoreSpecialFolderKind role) {
        ThrowIfUnavailable();
        return _core.TryConfigureFolderRole(folderId, role);
    }

    /// <summary>Adds a folder. A null parent places it under <see cref="RootFolderId"/>.</summary>
    /// <exception cref="OfficeLimitExceededException">
    /// The folder would exceed <see cref="EmailStorePstWriterOptions.MaxFolders"/> or
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/>. Nothing is added and the writer stays usable.
    /// </exception>
    public EmailStoreFolderId AddFolder(string name, EmailStoreFolderId? parentFolderId = null,
        string? containerClass = null) {
        ThrowIfUnavailable();
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        return new EmailStoreFolderId(_core.AddFolder(name, parentFolderId?.Value, containerClass,
            EmailStoreSpecialFolderKind.Unknown));
    }

    /// <summary>Adds a folder with a supported standard Outlook default-folder identity.</summary>
    /// <exception cref="OfficeLimitExceededException">
    /// The folder would exceed <see cref="EmailStorePstWriterOptions.MaxFolders"/> or
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/>. Nothing is added and the writer stays usable.
    /// </exception>
    public EmailStoreFolderId AddFolder(string name, EmailStoreSpecialFolderKind specialFolderKind,
        EmailStoreFolderId? parentFolderId = null, string? containerClass = null) {
        ThrowIfUnavailable();
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        return new EmailStoreFolderId(_core.AddFolder(name, parentFolderId?.Value, containerClass, specialFolderKind));
    }

    /// <summary>Adds a folder copied from another store. Its name can be empty, as Outlook leaves the store root.</summary>
    internal string CopyFolder(string name, string parentFolderId, string? containerClass,
        EmailStoreSpecialFolderKind specialFolderKind = EmailStoreSpecialFolderKind.Unknown) {
        ThrowIfUnavailable();
        return _core.AddFolder(name, parentFolderId, containerClass, specialFolderKind);
    }

    /// <summary>Writes one message or typed Outlook item into a folder.</summary>
    /// <exception cref="OfficeLimitExceededException">
    /// The item would exceed <see cref="EmailStorePstWriterOptions.MaxItems"/> or take <see cref="ProjectedLength"/>
    /// past <see cref="OfficeOutputOptions.MaxOutputBytes"/>. Nothing of the item is kept and the writer stays usable.
    /// </exception>
    public EmailStoreItemId AddItem(EmailStoreFolderId folderId, EmailDocument document, bool isAssociated = false,
        CancellationToken cancellationToken = default) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(document);
        return new EmailStoreItemId(_core.AddItem(folderId.Value, document, isAssociated, cancellationToken));
    }

    /// <summary>
    /// Writes a decoded FastTransfer item and its MAPI subobjects directly into a Unicode PST.
    /// The writer creates new PST identities and regenerates structural size fields.
    /// </summary>
    /// <exception cref="OfficeLimitExceededException">
    /// The item would exceed <see cref="EmailStorePstWriterOptions.MaxItems"/> or take <see cref="ProjectedLength"/>
    /// past <see cref="OfficeOutputOptions.MaxOutputBytes"/>. Nothing of the item is kept and the writer stays usable.
    /// </exception>
    public EmailStoreItemId AddFastTransferItem(EmailStoreFolderId folderId, FastTransferMessage message,
        CancellationToken cancellationToken = default) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(message);
        return new EmailStoreItemId(_core.AddFastTransferItem(folderId.Value, message, cancellationToken));
    }

    /// <summary>Flushes all working data and atomically commits a resumable integrity-checked checkpoint.</summary>
    public void Checkpoint() {
        ThrowIfUnavailable();
        _core.Checkpoint();
    }

    /// <summary>
    /// Flushes writer data and atomically commits bounded caller state in the same integrity-checked checkpoint.
    /// </summary>
    public void Checkpoint(byte[]? applicationState) {
        ThrowIfUnavailable();
        _core.Checkpoint(applicationState);
    }

    /// <summary>Marks this incomplete writer for cleanup instead of checkpoint retention on disposal.</summary>
    public void Abandon() {
        ThrowIfUnavailable();
        _core.Abandon();
    }

    /// <summary>Finalizes indexes and allocation maps, then atomically commits the PST.</summary>
    public EmailStorePstWriteReport Complete(CancellationToken cancellationToken = default) {
        ThrowIfUnavailable();
        EmailStorePstWriteReport report = _core.Complete(cancellationToken);
        _completed = true;
        return report;
    }

    /// <inheritdoc />
    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        _core.Dispose();
    }

    private void ThrowIfUnavailable() {
        if (_disposed) throw new ObjectDisposedException(nameof(EmailStorePstWriter));
        if (_completed) throw new InvalidOperationException("The PST writer has already completed.");
    }
}
