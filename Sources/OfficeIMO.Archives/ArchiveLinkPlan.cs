using System.ComponentModel;
using System.Runtime.InteropServices;

namespace OfficeIMO.Archives;

/// <summary>Collects the selected link members of one extraction, checks that every link stays inside the destination
/// before anything is published, and creates the links after the files are in place.</summary>
internal sealed class ArchiveLinkPlan {
    // Link paths are compared without case so that a case-insensitive destination cannot hide one link behind another name.
    private static readonly StringComparer PathComparer = StringComparer.OrdinalIgnoreCase;
    private readonly List<Link> _links = new();

    // Walk is the target joined to the link's folder before any ".." is applied, for the link-traversal check.
    private readonly record struct Link(string Path, bool Hard, string Target, string Resolved, string Walk);

    internal int Count => _links.Count;

    /// <summary>Applies the link policy to one selected link member: refuses it, leaves it out, or records it.</summary>
    internal void Add(ArchiveExtractionLinks policy, string path, ArchiveEntryKind kind, string? target, string format) {
        string description = kind == ArchiveEntryKind.HardLink ? "hard link" : "symbolic link";
        if (policy == ArchiveExtractionLinks.Skip) return;
        if (policy == ArchiveExtractionLinks.Refuse)
            throw new NotSupportedException(format + " member '" + path + "' is a " + description
                + ". Set Links to Skip or Create, or exclude it with IncludeFile.");
        if (string.IsNullOrEmpty(target) || target!.IndexOf('\0') >= 0)
            throw new ArchiveCorruptionException(format + " " + description + " '" + path + "' has no target.");
        bool hard = kind == ArchiveEntryKind.HardLink;
        string walk = hard ? target.Replace('\\', '/') : Join(path, target, path);
        _links.Add(new Link(path, hard, target, Normalize(walk, path), walk));
    }

    /// <summary>Checks the recorded links against each other and against the staged files, before publication.</summary>
    internal void Validate(IReadOnlyCollection<ExtractedArchiveFile> files) {
        var links = new HashSet<string>(_links.Select(link => link.Path), PathComparer);
        var extracted = new HashSet<string>(files.Select(file => file.RelativePath), PathComparer);
        foreach (Link link in _links) {
            if (extracted.Contains(link.Path)) throw new IOException("An archived link has the same path as an archived file: " + link.Path);
            if (link.Hard) {
                if (!extracted.Contains(link.Resolved))
                    throw new IOException("Hard link '" + link.Path + "' must name a file extracted by the same call: " + link.Target);
                continue;
            }
            // The walk follows the target one name at a time, as the filesystem does, so a path that runs through another
            // link is refused even when a later ".." would bring it back.
            var walked = new List<string>();
            foreach (string part in link.Walk.Split('/')) {
                if (part.Length == 0 || part == ".") continue;
                if (part == "..") { walked.RemoveAt(walked.Count - 1); continue; }
                walked.Add(part);
                if (links.Contains(string.Join("/", walked)))
                    throw new IOException("Symbolic link '" + link.Path + "' points through another link: " + link.Target);
            }
        }
        foreach (string path in links) {
            foreach (string other in links)
                if (other.Length > path.Length && other.StartsWith(path + "/", StringComparison.OrdinalIgnoreCase))
                    throw new IOException("An archived link is used as a folder: " + path);
        }
    }

    /// <summary>Creates the links in the published destination and returns their relative paths.</summary>
    internal IReadOnlyList<string> Create(string destination, IReadOnlyCollection<ExtractedArchiveFile> published,
        ArchiveExtractionOverwrite policy, CancellationToken token) {
        if (_links.Count == 0) return Array.Empty<string>();
        var available = new HashSet<string>(published.Select(file => file.RelativePath), PathComparer);
        var created = new List<string>();
        foreach (Link link in _links.OrderBy(link => link.Path, StringComparer.Ordinal)) {
            token.ThrowIfCancellationRequested();
            string path = Full(destination, link.Path);
            string target = Full(destination, link.Resolved);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            ArchivePaths.RejectLinks(Path.GetDirectoryName(path)!, destination);
            ArchivePaths.RejectLinks(target, destination);
            if (Directory.Exists(path) && !IsLink(path)) throw new IOException("A folder is in the way of an archived link: " + path);
            if (File.Exists(path) || IsLink(path)) {
                if (policy is ArchiveExtractionOverwrite.Fail or ArchiveExtractionOverwrite.Skip) continue;
                File.Delete(path);
            }
            if (link.Hard) {
                // A merge that kept an existing file at the target would link to a file this extraction did not write.
                if (!available.Contains(link.Resolved))
                    throw new IOException("Hard link '" + link.Path + "' names a file the extraction left in place: " + link.Target);
                CreateHardLink(path, target);
            } else {
                CreateSymbolicLink(path, link.Target.Replace('/', Path.DirectorySeparatorChar), Directory.Exists(target));
            }
            created.Add(link.Path);
        }
        return created.AsReadOnly();
    }

    /// <summary>Joins a relative symbolic link target to the link's folder, refusing absolute targets.</summary>
    private static string Join(string linkPath, string target, string subject) {
        string text = target.Replace('\\', '/');
        if (text.StartsWith("/", StringComparison.Ordinal) || text.Length >= 2 && text[1] == ':')
            throw new IOException("Symbolic link '" + subject + "' has an absolute target: " + target);
        int slash = linkPath.LastIndexOf('/');
        string folder = slash < 0 ? string.Empty : linkPath.Substring(0, slash);
        return folder.Length == 0 ? text : folder + "/" + text;
    }

    private static string Normalize(string path, string subject) {
        var parts = new List<string>();
        foreach (string part in path.Replace('\\', '/').Split('/')) {
            if (part.Length == 0 || part == ".") continue;
            if (part == "..") {
                if (parts.Count == 0) throw new IOException("Link '" + subject + "' points outside the destination.");
                parts.RemoveAt(parts.Count - 1);
            } else parts.Add(part);
        }
        return string.Join("/", parts);
    }

    private static string Full(string destination, string relative) =>
        relative.Length == 0 ? destination : Path.Combine(destination, relative.Replace('/', Path.DirectorySeparatorChar));

    private static bool IsLink(string path) {
        try { return (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0; }
        catch (FileNotFoundException) { return false; }
        catch (DirectoryNotFoundException) { return false; }
    }

    private static void CreateSymbolicLink(string path, string target, bool directory) {
#if NET6_0_OR_GREATER
        if (directory) Directory.CreateSymbolicLink(path, target);
        else File.CreateSymbolicLink(path, target);
#else
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
            // SYMBOLIC_LINK_FLAG_ALLOW_UNPRIVILEGED_CREATE lets Developer Mode accounts create links.
            if (!NativeMethods.CreateSymbolicLinkW(path, target, (directory ? 1 : 0) | 2)) throw Failure("symbolic link", path);
        } else if (NativeMethods.symlink(target, path) != 0) throw Failure("symbolic link", path);
#endif
    }

    private static void CreateHardLink(string path, string target) {
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
            if (!NativeMethods.CreateHardLinkW(path, target, IntPtr.Zero)) throw Failure("hard link", path);
        } else if (NativeMethods.link(target, path) != 0) throw Failure("hard link", path);
    }

    private static IOException Failure(string kind, string path) =>
        new("Cannot create " + kind + " " + path + ": " + new Win32Exception(Marshal.GetLastWin32Error()).Message);

    private static class NativeMethods {
        [DllImport("libc", SetLastError = true, CharSet = CharSet.Ansi)]
        internal static extern int link(string existing, string created);
        [DllImport("kernel32", SetLastError = true, CharSet = CharSet.Unicode)]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool CreateHardLinkW(string created, string existing, IntPtr security);
#if !NET6_0_OR_GREATER
        [DllImport("libc", SetLastError = true, CharSet = CharSet.Ansi)]
        internal static extern int symlink(string target, string created);
        [DllImport("kernel32", SetLastError = true, CharSet = CharSet.Unicode)]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool CreateSymbolicLinkW(string created, string target, int flags);
#endif
    }
}
