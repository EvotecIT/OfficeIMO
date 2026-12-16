using OfficeIMO.Internal;
namespace OfficeIMO;

public sealed partial record OfficeBatchReport {
    /// <summary>Serializes bounded observational state. The report never authorizes checkpoint reuse.</summary>
    public string ToJson() => OfficeBatchReportStore.Serialize(this);
    /// <summary>Reads strict bounded JSON without checking local writer activity.</summary>
    public static OfficeBatchReport Parse(string json) => OfficeBatchReportStore.Deserialize(json);
    /// <summary>Reads a saved report, recovering abandoned unfinished records as Interrupted.</summary>
    /// <param name="path">The report file to read.</param>
    /// <param name="cancellationToken">Cancels before the file is read.</param>
    public static OfficeBatchReport Load(string path, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeBatchReportStore.ReadFile(path);
    }
    /// <summary>Writes the observational report atomically.</summary>
    /// <param name="path">The report file to write.</param>
    /// <param name="fileConflict">What to do when the file exists: <see cref="OfficeFileConflictPolicy.Fail"/>, the default, keeps it;
    /// <see cref="OfficeFileConflictPolicy.Replace"/> replaces it atomically.</param>
    public void Save(string path, OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Fail) {
        if (fileConflict != OfficeFileConflictPolicy.Fail && fileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentOutOfRangeException(nameof(fileConflict), fileConflict, "A batch report is saved to the path it is given, so use Fail or Replace.");
        string fullPath = Path.GetFullPath(path);
        OfficeBatchExecutor.EnsureNoLinks(fullPath);
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(ToJson());
        OfficeIMO.Core.Internal.OfficeFileCommit.WriteAtomically(fullPath, stream => {
            OfficeRuntimeCompatibility.WriteAll(stream, bytes); if (stream is FileStream file) file.Flush(true);
        }, conflictPolicy: fileConflict == OfficeFileConflictPolicy.Replace
            ? OfficeIMO.Core.Internal.OfficeFileCommit.ConflictPolicy.Replace
            : OfficeIMO.Core.Internal.OfficeFileCommit.ConflictPolicy.FailIfExists);
    }
    /// <summary>Checks the local report writer lease without treating timestamps as activity evidence.</summary>
    public static bool IsActive(string path) => OfficeBatchReportStore.IsActive(path);
    /// <summary>Removes only an inactive valid recorded report and its matching lease.</summary>
    internal static bool TryDeleteFinished(string path) => OfficeBatchReportStore.TryDeleteFinished(path);
}
