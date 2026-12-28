using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

internal sealed partial class ArchivePaths {
    private readonly HashSet<string> _files = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _directories = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _explicitDirectories = new(StringComparer.OrdinalIgnoreCase);
    private readonly ArchiveLimits _limits;
    private readonly long? _maximumIndexBytes;
    private readonly bool _writing;
    private long _indexBytes;
    // A registered folder, without its '/': that of the last path. It passed every check and so did its parents, which are registered too.
    private string _parent = string.Empty;

    /// <param name="limits">The path length and depth limits.</param>
    /// <param name="maximumIndexBytes">The bound on retained path index memory, or null.</param>
    /// <param name="writing">True when the paths come from a writer's caller, whose invalid input raises
    /// <see cref="InvalidDataException"/> instead of reporting corrupt archive data.</param>
    /// <param name="rules">The naming rules extraction follows, or null for those of this platform.</param>
    internal ArchivePaths(ArchiveLimits limits, long? maximumIndexBytes = null, bool writing = false, NameRules? rules = null) {
        _limits = limits;
        _maximumIndexBytes = maximumIndexBytes;
        _writing = writing;
        _windows = (rules ?? Platform) == NameRules.Windows;
        FoldsNames = (rules ?? Platform) != NameRules.Exact;
        Names = FoldsNames ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;
        _claimed = new HashSet<string>(Names);
        _folders = new Dictionary<string, (string Path, string? Reason)>(Names);
        _numbers = new Dictionary<string, int>(Names);
        _authored = new Dictionary<string, string>(Names);
        _links = new HashSet<string>(Names);
    }

    /// <summary>Makes room for this many files at once.</summary>
    internal void Reserve(int files) {
#if NET8_0_OR_GREATER
        _files.EnsureCapacity(files);
#endif
    }

    internal string Add(string authored) {
        string path = Validate(authored);
        string key = path.Normalize(NormalizationForm.FormC);
        if (_directories.ContainsKey(key) || !_files.Add(key)) throw Invalid(_writing, "Archive member paths collide: " + authored);
        int unregistered;
        try {
            unregistered = CheckParents(path, authored);
            ChargeIndex(key, 0);
        } catch {
            // A refused path leaves the set unchanged.
            _files.Remove(key);
            throw;
        }
        AddParents(path, unregistered);
        return path;
    }
    /// <summary>Registers an explicit directory record, such as a ZIP entry ending in '/', without publishing a file.</summary>
    internal string AddDirectory(string authored) {
        string path = Validate(authored);
        string key = path.Normalize(NormalizationForm.FormC);
        if (_explicitDirectories.Contains(key)) throw Invalid(_writing, "Archive directory records collide: " + authored);
        int unregistered = CheckParents(path + "/", authored);
        ChargeIndex(key, 0);
        _explicitDirectories.Add(key);
        AddParents(path + "/", unregistered);
        return path;
    }
    /// <summary>The path with forward slashes and without "." segments, which name the folder they stand in. A ".." segment
    /// stays, so that it is refused.</summary>
    internal static string WithoutDotSegments(string authored) {
        string path = authored.Replace('\\', '/');
        return path != "." && !path.Contains("./") && !path.EndsWith("/.", StringComparison.Ordinal) ? path
            : string.Join("/", path.Split('/').Where(segment => segment != "."));
    }

    /// <summary>Whether a directory record names the archive's root, such as the "./" that tar writes for a whole folder.
    /// It has no output path of its own.</summary>
    internal static bool IsRoot(string authored) => authored.Length != 0 && WithoutDotSegments(authored).Length == 0;

    internal string Validate(string authored) {
        string path = WithoutDotSegments(authored);
        if (OfficeArchiveSafety.IsUnsafePath(path))
            throw Invalid(_writing, "Archive member has an unsafe or oversized relative path: " + authored);
        RecallFolder(path);
        for (int start = KnownFolder(path), end; start <= path.Length; start = end + 1) {
            end = path.IndexOf('/', start);
            if (end < 0) end = path.Length;
            if (!IsPlainSegment(path, start, end)) ValidateSegment(path.Substring(start, end - start), _writing);
        }
        CheckLimits(path);
        return path;
    }
    private void CheckLimits(string path) {
        ArchiveLimits.Check(path.Length, _limits.PathLength, "MaxPathLength");
        int depth = 1;
        for (int separator = path.IndexOf('/'); separator >= 0; separator = path.IndexOf('/', separator + 1)) depth++;
        ArchiveLimits.Check(depth, _limits.Depth, "MaxPathDepth");
    }

    /// <summary>The length of the part of a path, up to and with a '/', that it shares with the last folder. Folders keep
    /// the spelling they were registered with and no file can take their name, so that part needs no checking or adding again.</summary>
    private int KnownFolder(string path) {
        if (IsIn(path, _parent)) return _parent.Length + 1;
        int known = 0;
        for (int index = 0; index < path.Length && index < _parent.Length && path[index] == _parent[index]; index++)
            if (path[index] == '/') known = index + 1;
        return known;
    }

    private static bool IsIn(string path, string folder) =>
        folder.Length != 0 && path.Length > folder.Length && path[folder.Length] == '/' && path.StartsWith(folder, StringComparison.Ordinal);

    /// <summary>Makes a path's own folder the last one if it is registered with the same spelling, so that archives which
    /// alternate between folders check each of them once.</summary>
    private void RecallFolder(string path) {
        int length = path.LastIndexOf('/');
        if (length <= 0 || length == _parent.Length && IsIn(path, _parent)) return;
#if NET9_0_OR_GREATER
        ReadOnlySpan<char> folder = path.AsSpan(0, length);
        if (_directories.GetAlternateLookup<ReadOnlySpan<char>>().TryGetValue(folder, out string? registered) && folder.SequenceEqual(registered)) _parent = registered;
#else
        string folder = path.Substring(0, length);
        if (_directories.TryGetValue(folder, out string? registered) && registered == folder) _parent = registered;
#endif
    }

    /// <summary>Whether a segment certainly passes <see cref="ValidateSegment"/>. False only means that it needs the full check.</summary>
    private static bool IsPlainSegment(string path, int start, int end) {
        // A character takes at most three UTF-8 bytes, so 85 of them always fit in 255.
        if (end == start || end - start > 85 || path[end - 1] is '.' or ' ') return false;
        // Every device name starts with one of these letters.
        if (path[start] is 'A' or 'a' or 'C' or 'c' or 'L' or 'l' or 'N' or 'n' or 'P' or 'p') {
            int name = start;
            while (name < end && path[name] is not ('.' or ' ')) name++;
            if (name - start is >= 3 and <= 7) return false;
        }
        for (int index = start; index < end; index++)
            if (path[index] is < ' ' or ':' or '<' or '>' or '"' or '|' or '?' or '*' or '\\') return false;
        return true;
    }
    /// <summary>Rejects a path whose parents collide with registered paths before anything is registered, so a refused
    /// path leaves the set unchanged.</summary>
    /// <returns>The end of the first parent that is not registered yet, or -1. No parent below that one can be registered,
    /// as a folder or as a file.</returns>
    private int CheckParents(string path, string authored) {
        for (int separator = path.IndexOf('/', KnownFolder(path)); separator >= 0; separator = path.IndexOf('/', separator + 1)) {
            string parent = path.Substring(0, separator);
            string parentKey = parent.Normalize(NormalizationForm.FormC);
            if (_directories.TryGetValue(parentKey, out string? existing)) {
                if (!string.Equals(existing, parent, StringComparison.Ordinal))
                    throw Invalid(_writing, "Archive directory paths collide by case or Unicode normalization: " + authored);
                _parent = existing;
                continue;
            }
            if (_files.Contains(parentKey)) throw Invalid(_writing, "An archive file is also a parent directory: " + authored);
            return separator;
        }
        return -1;
    }

    private void AddParents(string path, int separator) {
        for (; separator >= 0; separator = path.IndexOf('/', separator + 1)) {
            string parent = path.Substring(0, separator);
            string parentKey = parent.Normalize(NormalizationForm.FormC);
            ChargeIndex(parentKey, parent.Length);
            _directories.Add(parentKey, parent);
            _parent = parent;
        }
    }
    private void ChargeIndex(string key, int originalLength) {
        if (!_maximumIndexBytes.HasValue) return;
        // Count retained UTF-16 strings and reserve space per hash-table entry, including resizes.
        long bytes = 128 + 2L * (key.Length + (long)originalLength);
        ArchiveLimits.Add(ref _indexBytes, bytes, _maximumIndexBytes.Value, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
    }

    private static Exception Invalid(bool writing, string message) =>
        writing ? new InvalidDataException(message) : ArchiveCorruption.Create(message);

    internal static void ValidateSegment(string part, bool writing = false) {
        if (part.Length == 0 || part.Length > 255 || Encoding.UTF8.GetByteCount(part) > 255)
            throw Invalid(writing, "Archive member has an empty or oversized path segment.");
        int dot = part.IndexOf('.');
        // Win32 ignores spaces before the extension when matching devices, so "CON .txt" is CON.
        string baseName = (dot < 0 ? part : part.Substring(0, dot)).TrimEnd(' ');
        if (part.EndsWith(".", StringComparison.Ordinal)
            || part.EndsWith(" ", StringComparison.Ordinal) || part.Any(c => c < 32 || ":<>\"|?*/\\".IndexOf(c) >= 0)
            || IsDevice(baseName)) throw Invalid(writing, "Archive member has a nonportable path segment: '" + part + "'");
    }
    /// <summary>Rejects a linked node or links inside a controlled subtree, trusting caller and OS ancestors.</summary>
    internal static void RejectLinks(string fullPath, string? controlledRoot = null) {
        string target = NormalizeLinkPath(fullPath);
        string boundary = NormalizeLinkPath(controlledRoot ?? fullPath);
        StringComparison comparison = Path.DirectorySeparatorChar == '\\' ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        string prefix = boundary.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? boundary : boundary + Path.DirectorySeparatorChar;
        if (!string.Equals(target, boundary, comparison) && !target.StartsWith(prefix, comparison))
            throw new IOException("Extraction paths must remain inside the controlled staging directory.");
        string? current = target;
        while (!string.IsNullOrEmpty(current)) {
            try {
                if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("Extraction paths must not contain symbolic links or reparse points: " + current);
            } catch (FileNotFoundException) { } catch (DirectoryNotFoundException) { }
            if (string.Equals(current, boundary, comparison)) break;
            current = Path.GetDirectoryName(current);
        }
    }
    private static string NormalizeLinkPath(string path) {
        string full = Path.GetFullPath(path);
        int rootLength = Path.GetPathRoot(full)!.Length;
        string trimmed = full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        return trimmed.Length < rootLength ? full.Substring(0, rootLength) : trimmed;
    }
    internal static bool IsDevice(string value) => value.Equals("CON", StringComparison.OrdinalIgnoreCase)
        || value.Equals("CONIN$", StringComparison.OrdinalIgnoreCase) || value.Equals("CONOUT$", StringComparison.OrdinalIgnoreCase)
        || value.Equals("PRN", StringComparison.OrdinalIgnoreCase) || value.Equals("AUX", StringComparison.OrdinalIgnoreCase)
        || value.Equals("NUL", StringComparison.OrdinalIgnoreCase)
        || value.Length == 4 && (value.StartsWith("COM", StringComparison.OrdinalIgnoreCase) || value.StartsWith("LPT", StringComparison.OrdinalIgnoreCase))
            // Windows also reserves the ISO-8859-1 superscript digits 1, 2 and 3 in these device names.
            && (value[3] >= '1' && value[3] <= '9' || value[3] == '\u00b9' || value[3] == '\u00b2' || value[3] == '\u00b3');
}
