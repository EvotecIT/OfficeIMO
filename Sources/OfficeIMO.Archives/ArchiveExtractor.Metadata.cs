using System.Runtime.InteropServices;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    private static string StagingPath(string staging, string path) {
        string target = Path.GetFullPath(Path.Combine(staging, path.Replace('/', Path.DirectorySeparatorChar)));
        ArchivePaths.RejectLinks(target, staging);
        return target;
    }

    private static void ApplyFileMetadata(string staging, string path, DateTimeOffset? lastWriteTime, int? unixMode, ArchiveLimits limits) {
        string target = StagingPath(staging, path);
        if (FilesystemTime(lastWriteTime) is DateTime time) File.SetLastWriteTimeUtc(target, time);
#if NET6_0_OR_GREATER
        if (limits.RestoreUnixExecutePermissions && unixMode.HasValue && !OperatingSystem.IsWindows()) {
            const UnixFileMode execute = UnixFileMode.UserExecute | UnixFileMode.GroupExecute | UnixFileMode.OtherExecute;
            File.SetUnixFileMode(target, (File.GetUnixFileMode(target) & ~execute) | ((UnixFileMode)unixMode.Value & execute));
        }
#endif
    }

    private static DateTime? FilesystemTime(DateTimeOffset? timestamp) {
        DateTime? time = timestamp?.UtcDateTime;
        return RuntimeInformation.IsOSPlatform(OSPlatform.Windows) && time < new DateTime(1601, 1, 1) ? null : time;
    }

    private static void PublishDirectories(string staging, List<(string Path, DateTimeOffset? LastWriteTime)> directories,
        CancellationToken token) {
        // Creating children changes their parents' times. Set authored directory times after every child exists.
        foreach (var (path, lastWriteTime) in directories.OrderByDescending(entry => entry.Path.Length)) {
            token.ThrowIfCancellationRequested();
            string target = StagingPath(staging, path);
            Directory.CreateDirectory(target);
            ArchivePaths.RejectLinks(target, staging);
            if (FilesystemTime(lastWriteTime) is DateTime time) Directory.SetLastWriteTimeUtc(target, time);
        }
    }
}
