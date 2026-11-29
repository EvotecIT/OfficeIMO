namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    private static string StagingPath(string staging, string path) {
        string target = Path.GetFullPath(Path.Combine(staging, path.Replace('/', Path.DirectorySeparatorChar)));
        ArchivePaths.RejectLinks(target, staging);
        return target;
    }

    private static void ApplyFileMetadata(string staging, string path, DateTimeOffset? lastWriteTime, int? unixMode, ArchiveLimits limits) {
        string target = StagingPath(staging, path);
        if (lastWriteTime.HasValue) File.SetLastWriteTimeUtc(target, lastWriteTime.Value.UtcDateTime);
#if NET6_0_OR_GREATER
        if (limits.RestoreUnixExecutePermissions && unixMode.HasValue && !OperatingSystem.IsWindows()) {
            const UnixFileMode execute = UnixFileMode.UserExecute | UnixFileMode.GroupExecute | UnixFileMode.OtherExecute;
            File.SetUnixFileMode(target, (File.GetUnixFileMode(target) & ~execute) | ((UnixFileMode)unixMode.Value & execute));
        }
#endif
    }

    private static void PublishDirectories(string staging, List<(string Path, DateTimeOffset? LastWriteTime)> directories,
        CancellationToken token) {
        // Creating children changes their parents' times. Set authored directory times after every child exists.
        foreach (var (path, lastWriteTime) in directories.OrderByDescending(entry => entry.Path.Length)) {
            token.ThrowIfCancellationRequested();
            string target = StagingPath(staging, path);
            Directory.CreateDirectory(target);
            ArchivePaths.RejectLinks(target, staging);
            if (lastWriteTime.HasValue) Directory.SetLastWriteTimeUtc(target, lastWriteTime.Value.UtcDateTime);
        }
    }
}
