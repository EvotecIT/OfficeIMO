namespace OfficeIMO.Email.Store;

/// <summary>Dependency-free mailbox-store conversion entry points.</summary>
public static partial class EmailStoreConverter {
    /// <summary>Deletes one migration checkpoint, its writer-owned files, and its exact verification journal.</summary>
    public static void DeletePstConversionCheckpoint(string checkpointPath) {
        ArgumentException.ThrowIfNullOrWhiteSpace(checkpointPath);
        string fullPath = Path.GetFullPath(checkpointPath);
        if (!PstStoreWriterCore.TryReadCheckpointApplicationState(fullPath,
                out byte[]? applicationState)) return;
        PstConversionCheckpointState state = PstConversionCheckpointState.Deserialize(
            applicationState ?? throw new InvalidDataException(
                "The PST writer checkpoint has no migration state."));
        string expectedMappingPath = string.Concat(fullPath, ".verify-map");
        if (state.MappingPath != null && !EmailStorePathIdentity.AreEquivalent(
                state.MappingPath, expectedMappingPath)) {
            throw new InvalidDataException(
                "The migration verification journal path is inconsistent.");
        }
        try { if (state.MappingPath != null && File.Exists(expectedMappingPath)) File.Delete(expectedMappingPath); }
        catch (UnauthorizedAccessException) { throw; }
        catch (IOException) { throw; }
        EmailStorePstWriter.DeleteCheckpoint(fullPath);
    }

    /// <summary>Opens a PST, OST, OLM, MBOX, EML, or mailbox directory and writes a new Unicode PST.</summary>
    public static EmailStorePstConversionReport ConvertToPst(string sourcePath,
        string destinationPath, EmailStoreReaderOptions? readerOptions = null,
        EmailStorePstConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        string source = Path.GetFullPath(sourcePath);
        string destination = Path.GetFullPath(destinationPath);
        if (EmailStorePathIdentity.AreEquivalent(source, destination)) {
            throw new InvalidOperationException("Store conversion always writes a different destination file; in-place PST/OST mutation is not supported.");
        }
        using EmailStoreSession session = EmailStoreSession.Open(source,
            readerOptions, cancellationToken);
        return session.SaveAsPst(destination, conversionOptions, cancellationToken);
    }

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

    /// <summary>
    /// Converts a whole PST, OST, mbox, Maildir or other readable store into an mbox tree, a Maildir tree or
    /// one Zimbra TGZ archive, whose file path is then the destination.
    /// Folder hierarchy, read/answered/flagged/deleted flags and dates are kept where the destination can hold them;
    /// everything else is reported through the loss policy. Messages are streamed one at a time.
    /// </summary>
    public static EmailStoreMailboxConversionReport ConvertMailbox(string sourcePath,
        string destinationDirectory, EmailStoreMailboxFormat format,
        EmailStoreReaderOptions? readerOptions = null,
        EmailStoreMailboxConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        using EmailStoreSession session = EmailStoreSession.Open(Path.GetFullPath(sourcePath),
            readerOptions, cancellationToken);
        return session.ConvertMailbox(destinationDirectory, format, options, cancellationToken);
    }
}
