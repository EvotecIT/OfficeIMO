using OfficeIMO.Internal;
using System.Runtime.InteropServices;

namespace OfficeIMO.Email.Store;

internal static class ThunderbirdMigrationPaths {
    internal const string LocalFolders = "Local Folders";
    internal const string BundleName = "bundle";

    internal static string Destination(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        string root = Path.GetPathRoot(fullPath) ?? string.Empty;
        while (fullPath.Length > root.Length &&
               (fullPath[fullPath.Length - 1] == Path.DirectorySeparatorChar ||
                fullPath[fullPath.Length - 1] == Path.AltDirectorySeparatorChar)) {
            fullPath = fullPath.Substring(0, fullPath.Length - 1);
        }
        if (fullPath.Length == root.Length) throw new ArgumentException("Choose a destination below the file system root.", nameof(path));
        return fullPath;
    }

    internal static string Workspace(string destination) =>
        Path.Combine(Path.GetDirectoryName(destination)!, ".officeimo-mailbox-" + DestinationFingerprint(destination));

    internal static string DestinationFingerprint(string destination) =>
        EmailHashing.ComputeSha256HexLower(OfficePathIdentity.NormalizeDirectoryEntry(destination));

    internal static string ResolveMailbox(string bundle, string relativePath) {
        string[] segments = relativePath.Split('/');
        for (int index = 0; index < segments.Length; index++) {
            string segment = segments[index];
            if (string.IsNullOrEmpty(segment) || segment == "." || segment == ".." ||
                segment.IndexOfAny(new[] { '\\', ':', '\0' }) >= 0 ||
                segment.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 ||
                index < segments.Length - 1 && !segment.EndsWith(".sbd", StringComparison.Ordinal)) {
                throw new InvalidDataException("The mailbox manifest contains an invalid relative path.");
            }
        }
        return Path.Combine(Path.Combine(bundle, LocalFolders), Path.Combine(segments));
    }

    internal static bool Exists(string path) => GetEntryAttributes(path).HasValue;

    internal static FileAttributes? GetEntryAttributes(string path) {
        try {
            return File.GetAttributes(path);
        } catch (FileNotFoundException) {
            return null;
        } catch (DirectoryNotFoundException) {
            return null;
        }
    }

    internal static bool IsRegularDirectory(FileAttributes attributes) =>
        (attributes & (FileAttributes.Directory | FileAttributes.ReparsePoint)) == FileAttributes.Directory;

    internal static void RequireDirectory(string path) => RequireEntry(path, directory: true);
    internal static void RequireFile(string path) => RequireEntry(path, directory: false);

    private static void RequireEntry(string path, bool directory) {
        FileAttributes attributes = File.GetAttributes(path);
        bool expectedType = directory ? IsRegularDirectory(attributes) :
            (attributes & (FileAttributes.Directory | FileAttributes.ReparsePoint)) == 0;
        if (!expectedType ||
            (!directory && (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || OfficePathIdentity.IsDarwinFileSystem) &&
                !OfficePathIdentity.GetMetadata(path).IsRegularFile)) {
            throw new InvalidDataException("The migration path is not a regular " +
                (directory ? "directory." : "file."));
        }
    }
}
