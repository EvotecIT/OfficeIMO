namespace OfficeIMO;

public sealed partial record OfficeBatchOptions {
    /// <summary>Reads a bounded saved definition. Relative paths resolve against the file's directory; secrets remain unresolved.</summary>
    /// <param name="path">The definition file to read.</param>
    /// <param name="cancellationToken">Cancels before the file is read.</param>
    public static OfficeBatchOptions Load(string path, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeBatchOptionsSerializer.ReadFile(path);
    }
    /// <summary>Reads a bounded saved definition using an explicit absolute base directory.</summary>
    public static OfficeBatchOptions Parse(string json, string baseDirectory) => OfficeBatchOptionsSerializer.Deserialize(json, baseDirectory);
    /// <summary>Saves a portable definition atomically. Runtime passwords and advanced settings are rejected.</summary>
    /// <param name="path">The definition file to write.</param>
    /// <param name="fileConflict">What to do when the file exists: <see cref="OfficeFileConflictPolicy.Fail"/>, the default, or
    /// <see cref="OfficeFileConflictPolicy.Replace"/>, which replaces it only if it did not change while saving.</param>
    /// <returns>The save report.</returns>
    public OfficeConversionReport Save(string path, OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Fail) {
        if (fileConflict != OfficeFileConflictPolicy.Fail && fileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentOutOfRangeException(nameof(fileConflict), fileConflict, "A batch definition is saved to the path it is given, so use Fail or Replace.");
        var saved = new OfficeIMO.Core.Internal.OfficeSaveReport("Batch definition");
        OfficeBatchOptionsSerializer.SaveFile(this, path, fileConflict == OfficeFileConflictPolicy.Replace);
        return saved.ToPath(path, 1);
    }
    /// <summary>Serializes portable settings using paths relative to an explicit absolute job directory.</summary>
    public string ToJson(string baseDirectory) => OfficeBatchOptionsSerializer.Serialize(this, baseDirectory);
}
