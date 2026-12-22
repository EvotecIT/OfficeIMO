using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Collects the selected link members of one extraction, checks that every link stays inside the destination
/// before anything is published, and creates the links once the files are in place: in staging before a new destination
/// is published, or after a merge into an existing one.</summary>
internal sealed class ArchiveLinkPlan {
    // Link paths are compared without case and in one Unicode form, so that a case- or normalization-insensitive
    // destination cannot hide one link behind another name, unless Validate is told to keep such names apart.
    private bool _distinctNames;
    private StringComparer PathComparer => _distinctNames ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase;
    private string Key(string path) => _distinctNames ? path : path.Normalize(NormalizationForm.FormC);
    private readonly List<Link> _links = new();
    private readonly int _maxPathLength, _maxDepth;

    internal ArchiveLinkPlan(int maxPathLength, int maxDepth) {
        _maxPathLength = maxPathLength;
        _maxDepth = maxDepth;
    }

    // Walk is the target joined to the link's folder before any ".." is applied, for the link-traversal check.
    private readonly record struct Link(string Path, bool Hard, string Target, string Resolved, string Walk);

    internal int Count => _links.Count;

    /// <summary>Each recorded link with its target text.</summary>
    internal IEnumerable<(string Path, string Target)> Targets => _links.Select(link => (link.Path, link.Target));

    /// <summary>The names chosen for this extraction, when members can be renamed or left out.</summary>
    internal ArchivePaths? Names { get; set; }

    /// <summary>Applies the link policy to one selected link member: refuses it, leaves it out, or records it.</summary>
    internal void Add(ArchiveExtractionLink policy, string path, ArchiveEntryKind kind, string? target, string format) {
        string description = kind == ArchiveEntryKind.HardLink ? "hard link" : "symbolic link";
        if (policy == ArchiveExtractionLink.Skip) return;
        if (policy == ArchiveExtractionLink.Refuse)
            throw new NotSupportedException(format + " member '" + path + "' is a " + description
                + ". Set Links to Skip or Create, or exclude it with IncludeFile.");
        if (string.IsNullOrEmpty(target) || target!.IndexOf('\0') >= 0)
            throw ArchiveCorruption.Create(format + " " + description + " '" + path + "' has no target.");
        // A target is bounded like a member name, so walking its steps stays proportional to an ordinary path.
        ArchiveLimits.Check(target.Length, _maxPathLength, nameof(ArchiveExtractionOptions.MaxPathLength));
        ArchiveLimits.Check(target.Count(character => character == '/' || character == '\\') + 1, _maxDepth,
            nameof(ArchiveExtractionOptions.MaxPathDepth));
        bool hard = kind == ArchiveEntryKind.HardLink;
        string walk = hard ? target.Replace('\\', '/') : Join(path, target, path);
        _links.Add(new Link(path, hard, target, Normalize(walk, path), walk));
    }

    /// <summary>Checks the recorded links against each other and against the staged files, before publication.</summary>
    /// <remarks>With <paramref name="distinctNames"/>, names that differ only by case or normalization are different paths. A
    /// volume can still fold them, so that is only safe when the links are then created in a fresh folder, where
    /// <see cref="Create"/> checks them again on disk.</remarks>
    internal void Validate(IReadOnlyCollection<ExtractedArchiveFile> files, bool distinctNames) {
        _distinctNames = distinctNames;
        if (Names != null) FollowNames(Names);
        var links = new HashSet<string>(_links.Select(link => Key(link.Path)), PathComparer);
        var extracted = new HashSet<string>(files.Select(file => Key(file.RelativePath)), PathComparer);
        // A hard link is bound to the exact name of an extracted file, so a differently normalized name already in a
        // merged destination cannot stand in for it.
        var exact = new HashSet<string>(files.Select(file => file.RelativePath), StringComparer.Ordinal);
        foreach (Link link in _links) {
            if (extracted.Contains(Key(link.Path))) throw new IOException("An archived link has the same path as an archived file: " + link.Path);
            if (link.Hard) {
                if (!exact.Contains(link.Resolved))
                    throw new IOException("Hard link '" + link.Path + "' must name a file extracted by the same call: " + link.Target);
                continue;
            }
            foreach (string step in Steps(link.Walk))
                if (links.Contains(Key(step)))
                    throw new IOException("Symbolic link '" + link.Path + "' points through another link: " + link.Target);
        }
        foreach (string path in links) {
            for (int slash = path.IndexOf('/'); slash > 0; slash = path.IndexOf('/', slash + 1))
                if (links.Contains(path.Substring(0, slash)))
                    throw new IOException("An archived link is used as a folder: " + path.Substring(0, slash));
        }
    }

    /// <summary>Points each link at the path its target was extracted to and drops links whose target was left out. The
    /// checks that follow see the final paths and targets only.</summary>
    private void FollowNames(ArchivePaths names) {
        // This asks which member a target names, so it follows the platform's names. The checks in Validate stay as careful
        // as the destination needs.
        var kept = new HashSet<string>(_links.Select(link => names.Key(link.Path)), names.Names);
        var omitted = new HashSet<string>(names.Names);
        var dependents = new Dictionary<string, List<int>>(names.Names);
        var pending = new Queue<string>();
        var resolved = new Link?[_links.Count];
        for (int index = 0; index < resolved.Length; index++) Follow(index);
        // Links that named one that was left out look again, whatever their order in the archive. What they find then is a
        // file, a folder or nothing, never another link, so each looks a fixed number of times.
        while (pending.Count != 0) {
            if (!dependents.TryGetValue(pending.Dequeue(), out List<int>? waiting)) continue;
            foreach (int index in waiting)
                if (resolved[index] != null) Follow(index);
        }
        _links.Clear();
        foreach (Link? link in resolved) if (link != null) _links.Add(link.Value);

        void Follow(int index) {
            Link authored = _links[index];
            Link? followed = Resolve(names, authored, kept);
            string[] steps = followed is not { } link ? Array.Empty<string>()
                : (link.Hard ? new[] { link.Resolved } : Steps(link.Walk)).Select(names.Key).ToArray();
            resolved[index] = followed;
            if (followed == null || steps.Any(omitted.Contains)) {
                resolved[index] = null;
                names.ReportLeftOut(names.AuthoredPath(authored.Path), authored.Hard ? ArchiveEntryKind.HardLink : ArchiveEntryKind.SymbolicLink,
                    "The member it links to was left out: " + authored.Target);
                names.Drop(authored.Path);
                string key = names.Key(authored.Path);
                kept.Remove(key);
                omitted.Add(key);
                pending.Enqueue(key);
                return;
            }
            foreach (string step in steps) {
                if (!kept.Contains(step)) continue;
                if (!dependents.TryGetValue(step, out List<int>? waiting)) dependents.Add(step, waiting = new List<int>());
                waiting.Add(index);
            }
        }
    }

    /// <summary>One link with its target at the extracted path, or null when what it names was left out.</summary>
    /// <remarks>A path the archive lists means that member, whatever is above it. Any other target that runs through a link
    /// goes where that link leads, so its text is never rewritten: Validate refuses it when the link on the way is created,
    /// and it goes with a link that is not. Files, folders and missing names on the way do not matter.</remarks>
    private static Link? Resolve(ArchivePaths names, Link link, HashSet<string> links) {
        string authored = link.Hard ? link.Path : names.AuthoredPath(link.Path);
        string walk = link.Hard ? link.Walk : Join(authored, link.Target, link.Path), resolved = Normalize(walk, link.Path);
        // A symbolic link starts in the folder it was extracted to, so that part of the walk passes nothing.
        int own = link.Hard ? 0 : authored.Count(character => character == '/');
        bool unchanged = link.Hard || Parent(authored) == Parent(link.Path);
        foreach (string step in Passed(walk, own, listed: names.Lists(resolved))) {
            string? at = names.Locate(step, hardLink: false);
            if (at != null && links.Contains(names.Key(at))) return link with { Walk = at, Resolved = at };
            if (names.IsLink(step)) return null;
            // The text also changes when it only passes a folder that moved, as in "moved/../file".
            unchanged &= at == step;
        }
        string? target = names.Locate(resolved, link.Hard);
        if (target == null) return null;
        if (unchanged && target == link.Resolved) return link;
        if (link.Hard) return new Link(link.Path, true, target, target, target);
        string relative = Relative(link.Path, target);
        return new Link(link.Path, false, relative, target, Join(link.Path, relative, link.Path));
    }

    /// <summary>The paths a walk goes through before its end, after its first <paramref name="own"/> names. For a target the
    /// archive lists, only those it comes back from.</summary>
    private static IEnumerable<string> Passed(string walk, int own, bool listed) {
        var walked = new List<string>();
        foreach (string part in walk.Split('/')) {
            if (part.Length == 0 || part == ".") continue;
            if (part != "..") { walked.Add(part); continue; }
            if (walked.Count > own) yield return string.Join("/", walked);
            walked.RemoveAt(walked.Count - 1);
            own = Math.Min(own, walked.Count);
        }
        if (listed) yield break;
        for (int count = own + 1; count < walked.Count; count++) yield return string.Join("/", walked.Take(count));
    }

    private static string Parent(string path) => path.Substring(0, Math.Max(path.LastIndexOf('/'), 0));

    /// <summary>The target text that leads from a link's folder to a path in the destination.</summary>
    private static string Relative(string linkPath, string target) {
        string[] from = linkPath.Split('/'), to = target.Split('/');
        int common = 0;
        while (common < from.Length - 1 && common < to.Length - 1 && from[common] == to[common]) common++;
        string text = string.Join("/", Enumerable.Repeat("..", from.Length - 1 - common).Concat(to.Skip(common)));
        if (text.Length == 0) return ".";
        // "a:b" alone would read as a drive.
        return text.Length > 1 && text[1] == ':' ? "./" + text : text;
    }

    /// <summary>The paths a symbolic link's target passes through, one name at a time as the filesystem follows it, so a
    /// target that runs through a link is caught even when a later ".." would bring it back.</summary>
    private static IEnumerable<string> Steps(string walk) {
        var walked = new List<string>();
        foreach (string part in walk.Split('/')) {
            if (part.Length == 0 || part == ".") continue;
            if (part == "..") { walked.RemoveAt(walked.Count - 1); continue; }
            walked.Add(part);
            yield return string.Join("/", walked);
        }
    }

    /// <summary>Checks the links against a destination that already holds files, before anything is merged into it: no
    /// link's folder or target may pass through an existing link, no folder may stand at a link's path, and a hard link
    /// may not name a file the merge keeps.</summary>
    internal void CheckMerge(string staging, string destination, ArchiveExtractionConflict policy) {
        foreach (Link link in _links) {
            CheckFilesystem(destination, link);
            RejectFolder(Full(destination, link.Path));
            if (link.Hard && File.Exists(Full(destination, link.Resolved))
                && !ArchiveExtractor.Replaces(policy, Full(staging, link.Resolved), Full(destination, link.Resolved)))
                throw new IOException("Hard link '" + link.Path + "' names a file the extraction would leave in place: " + link.Target);
        }
    }

    /// <summary>Refuses a link whose folder, or whose target at any step, is an existing link or reparse point.</summary>
    private static void CheckFilesystem(string root, Link link) {
        ArchivePaths.RejectLinks(Path.GetDirectoryName(Full(root, link.Path))!, root);
        if (link.Hard) ArchivePaths.RejectLinks(Full(root, link.Resolved), root);
        else foreach (string step in Steps(link.Walk)) ArchivePaths.RejectLinks(Full(root, step), root);
    }

    /// <summary>Creates the links under <paramref name="root"/>, the staging folder of a new destination or the destination a
    /// merge filled, and returns their relative paths. An existing entry at a link's path is replaced only under
    /// <see cref="ArchiveExtractionConflict.Overwrite"/>: links carry no time to compare, so the other policies keep it.
    /// In a <paramref name="fresh"/> folder every entry comes from this extraction and is never replaced.</summary>
    internal IReadOnlyList<string> Create(string root, IReadOnlyCollection<ExtractedArchiveFile> published,
        ArchiveExtractionConflict policy, bool fresh, CancellationToken token) {
        if (_links.Count == 0) return Array.Empty<string>();
        if (_distinctNames && !fresh) throw new InvalidOperationException("Links merged into an existing folder are compared without case.");
        var available = new HashSet<string>(published.Select(file => file.RelativePath), StringComparer.Ordinal);
        List<Link> ordered = _links.OrderBy(link => link.Path, StringComparer.Ordinal).ToList();
        // Every link's folder exists before the first link is made, so a symbolic link to a folder that only another
        // link's path creates still gets the folder kind Windows fixes at creation.
        foreach (Link link in ordered) {
            token.ThrowIfCancellationRequested();
            string path = Full(root, link.Path);
            CheckFilesystem(root, link);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            ArchivePaths.RejectLinks(Path.GetDirectoryName(path)!, root);
            RejectFolder(path);
        }
        var created = new List<string>();
        foreach (Link link in ordered) {
            token.ThrowIfCancellationRequested();
            string path = Full(root, link.Path);
            string target = Full(root, link.Resolved);
            CheckFilesystem(root, link);
            if (File.Exists(path) || IsLink(path)) {
                if (fresh) throw new IOException("An archived link has the same path as another member on this volume: " + link.Path);
                if (policy != ArchiveExtractionConflict.Overwrite) continue;
                File.Delete(path);
            }
            if (link.Hard) {
                // A merge that kept an existing file at the target would link to a file this extraction did not write.
                if (!available.Contains(link.Resolved))
                    throw new IOException("Hard link '" + link.Path + "' names a file the extraction left in place: " + link.Target);
                CreateHardLink(path, target);
            } else {
                // The written target uses the separators validation walked: on Unix a backslash would otherwise stay part of a name.
                CreateSymbolicLink(path, link.Target.Replace('\\', '/').Replace('/', Path.DirectorySeparatorChar), Directory.Exists(target));
            }
            created.Add(link.Path);
        }
        // Validation kept names apart that this volume may not. With every link in place, the disk decides whether a target
        // runs through one of them.
        if (_distinctNames)
            foreach (Link link in ordered) {
                token.ThrowIfCancellationRequested();
                CheckFilesystem(root, link);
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

    private static void RejectFolder(string path) {
        if (Directory.Exists(path) && !IsLink(path)) throw new IOException("A folder is in the way of an archived link: " + path);
    }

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
