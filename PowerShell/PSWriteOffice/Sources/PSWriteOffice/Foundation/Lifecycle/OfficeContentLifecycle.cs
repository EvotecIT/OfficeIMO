using OfficeIMO;

namespace PSWriteOffice.Foundation;

/// <summary>The file a content block published, and what its save reported.</summary>
internal sealed record OfficeContentSave(FileInfo File, OfficeConversionReport? Report);

/// <summary>Runs a document block and publishes its native save only after successful completion and loss validation.</summary>
internal static class OfficeContentLifecycle {
    /// <remarks>
    /// A new-document factory receives a private staging path. An open-document factory receives the input path
    /// and must disable autosave. Save writes only to the supplied staging path and returns the native-save report.
    /// With Rename an existing destination stays and the result names the numbered file.
    /// The existing destination remains unchanged when authoring, save, validation or disposal fails.
    /// </remarks>
    internal static OfficeContentSave Run<T>(string path, bool isNew, OfficeFileConflictPolicy conflict, bool allowLoss,
        Func<string, T> createOrLoad, Action<T> content, Func<T, string, bool, OfficeConversionReport?> save,
        CancellationToken cancellationToken = default, Action<OfficeConversionException>? nativeSaveFailure = null, string? sourcePath = null, bool saveRefusesLoss = false) where T : class, IDisposable {
        bool refuseExisting = conflict == OfficeFileConflictPolicy.Fail;
        OfficePath.ValidateDestination(path, refuseExisting);
        OfficeConversionReport? report = null;
        string directory = Path.GetDirectoryName(path)!;
        if (!Directory.Exists(directory)) throw new DirectoryNotFoundException("The output directory does not exist: " + directory);
        string stage = Path.Combine(directory, "." + Path.GetFileNameWithoutExtension(path) + "." + Guid.NewGuid().ToString("N") + Path.GetExtension(path));
        try {
            cancellationToken.ThrowIfCancellationRequested();
            using (T document = createOrLoad(isNew ? stage : sourcePath ?? path)) {
                using (var scope = OfficeDocumentContext.Push(document)) {
                    content(document);
                    cancellationToken.ThrowIfCancellationRequested();
                    try {
                        report = save((T)scope.Document, stage, allowLoss);
                        if (!allowLoss && !saveRefusesLoss) report?.ThrowIfLoss();
                    } catch (OfficeConversionException error) {
                        nativeSaveFailure?.Invoke(error);
                        throw;
                    }
                }
            }
            cancellationToken.ThrowIfCancellationRequested();
            OfficePath.ValidateDestination(path, refuseExisting);
            path = OfficeFile.Publish(stage, path, conflict);
            return new OfficeContentSave(new FileInfo(path), report?.WithOutputPath(path));
        } finally {
            if (File.Exists(stage)) File.Delete(stage);
        }
    }

    /// <summary>
    /// Saves to the staging file with the caller's settings. The block applies FileConflict when it publishes that file, so the
    /// save itself always replaces; native saves refuse Rename.
    /// </summary>
    internal static OfficeConversionReport? SaveStage(OfficeOutputOptions? options, Func<OfficeConversionReport?> save) {
        if (options == null) return save();
        OfficeFileConflictPolicy conflict = options.FileConflict;
        options.FileConflict = OfficeFileConflictPolicy.Replace;
        try { return save(); }
        finally { options.FileConflict = conflict; }
    }
}
