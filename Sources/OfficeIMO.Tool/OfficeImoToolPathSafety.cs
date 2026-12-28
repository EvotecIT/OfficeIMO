using OfficeIMO.Internal;

namespace OfficeIMO.Tool;

/// <summary>Provides link-aware path comparisons shared by command areas that write files.</summary>
internal static class OfficeImoToolPathSafety {
    /// <summary>Determines whether two paths resolve to the same file-system location.</summary>
    internal static bool PathsEqual(string firstPath, string secondPath) =>
        OfficePathIdentity.AreEquivalent(firstPath, secondPath);

    /// <summary>Returns a physical, filesystem-aware normalized path key.</summary>
    internal static string NormalizePath(string path) =>
        OfficePathIdentity.Normalize(path);

    /// <summary>Returns the stable physical identity for an existing filesystem entry.</summary>
    internal static string GetPhysicalIdentityKey(string path) =>
        OfficePathIdentity.GetPhysicalIdentityKey(path);

    /// <summary>Resolves every existing symbolic-link segment while preserving a non-existing tail.</summary>
    internal static string ResolveExistingLinks(string path) =>
        OfficePathIdentity.ResolvePhysicalPath(path);

    /// <summary>Determines whether a resolved candidate is the parent path itself or one of its descendants.</summary>
    internal static bool IsSameOrChildPath(string parentPath, string candidatePath) =>
        OfficePathIdentity.IsSameOrDescendant(candidatePath, parentPath);

    /// <summary>Opens a regular file for reading and refuses a file replaced during the open.</summary>
    /// <param name="path">The file to open.</param>
    /// <param name="followLinks">Whether a symbolic link to the file is followed; otherwise a link is refused.</param>
    /// <param name="allowedRoots">Resolved folders that must hold the opened file. Without them, any folder is accepted.</param>
    /// <param name="share">What other programs may do with the file while it is open.</param>
    internal static FileStream OpenRegularFileForRead(string path, bool followLinks = false, IReadOnlyList<string>? allowedRoots = null,
        FileShare share = FileShare.Read) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath)) throw new FileNotFoundException("The input file was not found.", path);
        if (!followLinks && (File.GetAttributes(fullPath) & FileAttributes.ReparsePoint) != 0)
            throw new InvalidDataException("The input file cannot be a symbolic link or reparse point.");
        bool restricted = allowedRoots is { Count: > 0 };
        if (!OfficePathIdentity.SupportsPhysicalIdentity && !restricted) return new FileStream(fullPath, FileMode.Open, FileAccess.Read, share, 81920);
        string physical = followLinks ? OfficePathIdentity.ResolvePhysicalPath(fullPath) : fullPath;
        string parent = Path.GetDirectoryName(physical) ?? throw new InvalidDataException("The input file has no parent directory.");
        if (!restricted) return OfficePathIdentity.OpenRegularFileForRead(physical, OfficePathIdentity.ResolvePhysicalPath(parent), 81920, share);
        // The path may lead elsewhere than when it was checked, so the opened file itself must lie in an allowed folder.
        string root = allowedRoots!.FirstOrDefault(allowed => IsSameOrChildPath(allowed, physical))
            ?? throw new UnauthorizedAccessException("The input file is outside the allowed folders.");
        // An allowed entry can also name one file; its folder was resolved together with it.
        return OfficePathIdentity.OpenRegularFileForRead(physical, File.Exists(root) ? Path.GetDirectoryName(root)! : root, 81920, share);
    }
}
