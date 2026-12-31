using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace OfficeIMO.TestSupport;

/// <summary>
/// The folder that holds everything a test run writes. The temporary folder of the test process, and of the
/// processes it starts, points to it, so <see cref="Path.GetTempPath"/> and <see cref="Path.GetTempFileName"/>
/// need no changes in tests. <see cref="TestRunFramework"/> deletes it when the run ends.
/// </summary>
internal static class TestRunFolder {
    // Named pipes on macOS live in the temporary folder and their paths end at 103 characters. The pipe of Studio
    // leaves ten for this folder.
    private const string Prefix = "oit-";
    private static readonly Regex OwnName = new("^" + Prefix + "[0-9a-f]{5}$", RegexOptions.CultureInvariant);
    private static readonly TimeSpan AbandonedAfter = TimeSpan.FromDays(1);
    private static readonly string[] Variables = RuntimeInformation.IsOSPlatform(OSPlatform.Windows)
        ? new[] { "TMP", "TEMP" }
        : new[] { "TMPDIR" };
    private static readonly string SystemTemporaryPath = System.IO.Path.GetTempPath();

    /// <summary>The full path of the folder.</summary>
    internal static string Path { get; } = ChoosePath();

    static TestRunFolder() => AppDomain.CurrentDomain.ProcessExit += static (_, _) => Delete(Path);

    private static string ChoosePath() {
        while (true) {
            string path = System.IO.Path.Combine(SystemTemporaryPath, Prefix + Guid.NewGuid().ToString("N").Substring(0, 5));
            if (!Directory.Exists(path)) return path;
        }
    }

    /// <summary>Creates the folder and makes it the temporary folder of this process.</summary>
    internal static void Use() {
        Directory.CreateDirectory(Path);
        foreach (string variable in Variables) Environment.SetEnvironmentVariable(variable, Path);
    }

    /// <summary>Creates an empty folder for one test.</summary>
    internal static string CreateDirectory() =>
        Directory.CreateDirectory(System.IO.Path.Combine(Path, Guid.NewGuid().ToString("N"))).FullName;

    /// <summary>Deletes the folder, and the folders of runs that were stopped before they could do so.</summary>
    internal static void Clean() {
        Delete(Path);
        DeleteAbandoned(SystemTemporaryPath, DateTime.UtcNow);
    }

    internal static void DeleteAbandoned(string parent, DateTime utcNow) {
        try {
            foreach (string folder in Directory.GetDirectories(parent, Prefix + "*")) {
                if (OwnName.IsMatch(System.IO.Path.GetFileName(folder)) &&
                    utcNow - Directory.GetLastWriteTimeUtc(folder) > AbandonedAfter) Delete(folder);
            }
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            // A folder that cannot be listed now is left for a later run.
        }
    }

    // Cleaning up must not fail a run: what is still in use stays, and a later run deletes it.
    private static void Delete(string folder) {
        if (!Directory.Exists(folder) || TryDelete(folder)) return;
        AllowDeletion(new DirectoryInfo(folder));
        TryDelete(folder);
    }

    private static bool TryDelete(string folder) {
        try {
            Directory.Delete(folder, recursive: true);
            return true;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            return false;
        }
    }

    // Tests leave read-only files, which Windows does not delete, and a file in use must not keep the others.
    private static void AllowDeletion(DirectoryInfo folder) {
        try {
            foreach (FileSystemInfo entry in folder.GetFileSystemInfos()) {
                try {
                    if ((entry.Attributes & FileAttributes.ReparsePoint) != 0) continue;
                    entry.Attributes = FileAttributes.Normal;
                    if (entry is DirectoryInfo child) AllowDeletion(child);
                    entry.Delete();
                } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
                    // Still in use.
                }
            }
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            // Not readable.
        }
    }
}
