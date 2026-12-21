using System.Runtime.InteropServices;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Chooses extraction paths under <see cref="ArchiveExtractionOptions.UnsupportedMembers"/>.</summary>
internal sealed partial class ArchivePaths {
    private const int MaxSegmentBytes = 255;
    private const string Taken = "Another member already uses this path.";
    private static readonly NameRules Platform = RuntimeInformation.IsOSPlatform(OSPlatform.Windows) ? NameRules.Windows
        : RuntimeInformation.IsOSPlatform(OSPlatform.OSX) ? NameRules.Folding : NameRules.Exact;

    /// <summary>How a platform's volumes normally treat names. Windows also restricts them.</summary>
    internal enum NameRules { Exact, Folding, Windows }

    private readonly bool _windows;
    /// <summary>Whether names that differ only by case or normalization are the same name.</summary>
    internal bool FoldsNames { get; }
    /// <summary>Compares the keys that <see cref="Key"/> returns.</summary>
    internal StringComparer Names { get; }

    // Every claimed path, the folder behind each authored folder name and why that changed, the last number given to a
    // repeated name, and, when links are created, where each authored member path is (null when left out).
    private readonly HashSet<string> _claimed;
    private readonly Dictionary<string, (string Path, string? Reason)> _folders;
    private readonly Dictionary<string, int> _numbers;
    private readonly Dictionary<string, string?> _members = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _authored = new(StringComparer.Ordinal);
    // The authored paths of links, the file extracted for a path that a link has, and the paths whose link was dropped.
    private HashSet<string>? _links;
    private Dictionary<string, string>? _filesBehindLinks;
    private HashSet<string>? _dropped;

    /// <summary>The path one member is extracted to, or null when it is not selected or is left out. Unless the policy is
    /// <see cref="ArchiveUnsupportedMember.Fail"/>, a member that is not selected does not reserve its name.</summary>
    internal string? Select(string authored, ArchiveEntryKind kind = ArchiveEntryKind.File) {
        if (_limits.UnsupportedMembers == ArchiveUnsupportedMember.Fail) {
            string portable = kind == ArchiveEntryKind.Directory ? AddDirectory(authored) : Add(authored);
            return _limits.Select(portable, kind) ? portable : null;
        }
        _limits.LinkPlan.Names = this;
        string path = authored.Replace('\\', '/');
        // Only the drive prefix of a relative name such as "a:b" is a naming question; everything else here is unsafe.
        bool drive = path.Length > 1 && path[1] == ':' && (path.Length == 2 || path[2] != '/');
        if (OfficeArchiveSafety.IsUnsafePath(drive ? "_" + path : path))
            throw Invalid(_writing, "Archive member has an unsafe or oversized relative path: " + authored);
        CheckLimits(path);
        if (!_limits.Select(path, kind)) return null;
        if (_limits.Links == ArchiveExtractionLink.Skip && kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink) return null;
        if (kind == ArchiveEntryKind.Special) {
            Place(path, kind, null);
            return Adjust(path, kind, null, "Device, FIFO and socket records are not extracted.");
        }

        string? reason = null;
        int slash = path.LastIndexOf('/');
        string? target = slash < 0 ? string.Empty : Folder(path.Substring(0, slash), ref reason);
        if (target != null) target = kind == ArchiveEntryKind.Directory
            ? Folder(target, path.Substring(slash + 1), ref reason) : Claim(target, path.Substring(slash + 1), folder: false, ref reason);
        if (target != null) CheckLimits(target);
        Place(path, kind, target);
        return string.Equals(target, path, StringComparison.Ordinal) ? path : Adjust(path, kind, target, reason ?? "The name differs from an earlier folder only by case or Unicode normalization.");
    }

    /// <summary>The extraction path of each member, by ordinal, for archives whose members were read before extraction.
    /// Under <see cref="ArchiveUnsupportedMember.Fail"/> reading has already checked the names.</summary>
    internal static string?[] Select(ArchiveLimits limits, int count,
        Func<int, (string Name, string Path, ArchiveEntryKind Kind)> member, CancellationToken token) {
        var paths = limits.UnsupportedMembers == ArchiveUnsupportedMember.Fail ? null : new ArchivePaths(limits, limits.Metadata);
        var targets = new string?[count];
        for (int ordinal = 0; ordinal < count; ordinal++) {
            token.ThrowIfCancellationRequested();
            var (name, path, kind) = member(ordinal);
            targets[ordinal] = paths != null ? paths.Select(name, kind) : limits.Select(path, kind) ? path : null;
        }
        return targets;
    }

    /// <summary>The path authored for a member extracted to <paramref name="path"/>.</summary>
    internal string AuthoredPath(string path) => _authored.TryGetValue(path, out string? authored) ? authored : path;

    /// <summary>Where an authored path is after extraction, or null when its member was left out. Paths that name no member
    /// follow their folder, but one with a name this platform does not allow leads nowhere.</summary>
    /// <param name="authored">The path as the archive names it.</param>
    /// <param name="hardLink">Whether a hard link names it. A hard link never means a folder.</param>
    /// <param name="folder">Whether the result is a folder that was extracted.</param>
    internal string? Locate(string authored, bool hardLink, out bool folder) {
        string current = string.Empty;
        folder = authored.Length == 0;
        if (folder) return current;
        bool usable = true;
        foreach (string part in authored.Split('/')) {
            string path = Join(current, part);
            folder = _folders.TryGetValue(Key(path), out var known);
            usable &= folder || Portable(part, _windows) == part;
            current = folder ? known.Path : path;
        }
        if (!_members.TryGetValue(authored, out string? member)) return usable ? current : null;
        // One path can name both a file and a folder. A symbolic link keeps meaning the one that has the path, or the folder
        // when the other was a link that was dropped.
        folder &= !hardLink && (current == authored ? member != authored : member == null && _dropped?.Contains(authored) == true);
        return folder ? current : member;
    }

    /// <summary>Whether the archive has a link at an authored path.</summary>
    internal bool IsLink(string authored) => _links?.Contains(Key(authored)) == true;

    /// <summary>Forgets a link that is not created after all, so its path means the file extracted for it, if any.</summary>
    internal void Drop(string path) {
        string authored = AuthoredPath(path);
        if (!_members.TryGetValue(authored, out string? member) || member != path) return;
        string? file = null;
        _filesBehindLinks?.TryGetValue(authored, out file);
        _members[authored] = file;
        if (file == null) (_dropped ??= new HashSet<string>(StringComparer.Ordinal)).Add(authored);
    }

    /// <summary>Remembers where a member went for the links that name it. The first member with a path keeps it, except
    /// that a member that was left out gives way to one that was not.</summary>
    private void Place(string authored, ArchiveEntryKind kind, string? target) {
        if (_limits.Links != ArchiveExtractionLink.Create || kind == ArchiveEntryKind.Directory && target != null) return;
        bool link = kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink;
        if (link && (_links ??= new HashSet<string>(Names)).Add(Key(authored))) ChargeIndex(authored, 0);
        if (_members.TryGetValue(authored, out string? earlier)) {
            if (target == null) return;
            if (earlier != null) {
                if (kind == ArchiveEntryKind.File && IsLink(authored) && !(_filesBehindLinks ??= new Dictionary<string, string>(StringComparer.Ordinal)).ContainsKey(authored)) {
                    ChargeIndex(authored, 0);
                    _filesBehindLinks.Add(authored, target);
                }
                return;
            }
        } else ChargeIndex(authored, 0);
        _members[authored] = target;
    }

    internal void ReportLeftOut(string path, ArchiveEntryKind kind, string reason) =>
        _limits.Adjusted.Add(new ArchiveExtractionAdjustment(path, kind, null, reason));

    private string? Adjust(string authored, ArchiveEntryKind kind, string? target, string reason) {
        ChargeIndex(authored, target?.Length ?? 0);
        if (target != null) _authored[target] = authored;
        _limits.Adjusted.Add(new ArchiveExtractionAdjustment(authored, kind, target, reason));
        return target;
    }

    /// <summary>The folder for an authored folder path, claimed on first use, or null when it cannot be created.</summary>
    private string? Folder(string authored, ref string? reason) {
        string? current = string.Empty;
        foreach (string part in authored.Split('/')) {
            current = Folder(current, part, ref reason);
            if (current == null) return null;
        }
        return current;
    }

    private string? Folder(string parent, string name, ref string? reason) {
        string portable = Portable(name, _windows);
        if (portable != name) {
            reason = Unsupported(name);
            if (_limits.UnsupportedMembers == ArchiveUnsupportedMember.Skip) return null;
        }
        // Folders are the same when their authored names are, so two that only share a replacement name stay apart.
        string key = Key(Join(parent, name));
        if (!_folders.TryGetValue(key, out var folder)) {
            string? changed = null;
            string? path = Claim(parent, name, folder: true, ref changed);
            if (path == null) {
                reason = changed;
                return null;
            }
            ChargeIndex(key, path.Length);
            folder = (path, changed);
            _folders.Add(key, folder);
        }
        reason ??= folder.Reason;
        return folder.Path;
    }

    /// <summary>Reserves a path for a file or folder, changing the name when the policy allows it.</summary>
    private string? Claim(string parent, string name, bool folder, ref string? reason) {
        bool rename = _limits.UnsupportedMembers == ArchiveUnsupportedMember.Rename;
        string portable = Portable(name, _windows);
        if (portable != name) {
            reason = Unsupported(name);
            if (!rename) return null;
        }
        string path = Join(parent, portable), key = Key(path);
        if (_claimed.Contains(key)) {
            reason = Taken;
            if (!rename) return null;
            // Long names lose their ends to the number, so names that become the same share one count.
            string numbered = Key(Join(parent, Fit(portable, " (" + int.MaxValue.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")", folder)));
            if (!_numbers.TryGetValue(numbered, out int number)) {
                number = 1;
                ChargeIndex(numbered, 0);
            }
            do {
                path = Join(parent, Fit(portable, " (" + (++number).ToString(System.Globalization.CultureInfo.InvariantCulture) + ")", folder));
                key = Key(path);
            } while (_claimed.Contains(key));
            _numbers[numbered] = number;
        }
        ChargeIndex(key, 0);
        _claimed.Add(key);
        return path;
    }

    /// <summary>A valid name for the target platform, or <paramref name="name"/> itself when it already is one.</summary>
    internal static string Portable(string name, bool windows) {
        string shortened = Fit(Allowed(name, windows), string.Empty, folder: false);
        // Shortening can uncover a device name.
        return Allowed(shortened, windows);
    }

    private static string Allowed(string name, bool windows) {
        // Shortening can also leave nothing, or only the dot before an extension.
        if (name is "" or "." or "..") return "_";
        if (windows) {
            char[] text = name.Select(character => character < 32 || ":<>\"|?*".IndexOf(character) >= 0 ? '_' : character).ToArray();
            if (text[text.Length - 1] is '.' or ' ') text[text.Length - 1] = '_';
            name = new string(text);
            int dot = name.IndexOf('.');
            string device = (dot < 0 ? name : name.Substring(0, dot)).TrimEnd(' ');
            if (IsDevice(device)) name = device + "_" + name.Substring(device.Length);
        }
        return name;
    }

    /// <summary>Adds a suffix before the extension and shortens the stem to the segment limit.</summary>
    private static string Fit(string name, string suffix, bool folder) {
        if (suffix.Length == 0 && Bytes(name) <= MaxSegmentBytes) return name;
        int dot = folder ? -1 : name.LastIndexOf('.');
        // A long tail after the last dot is part of the name rather than an extension.
        string extension = dot > 0 && Bytes(name.Substring(dot)) <= 32 ? name.Substring(dot) : string.Empty;
        string stem = name.Substring(0, name.Length - extension.Length);
        int allowed = MaxSegmentBytes - Bytes(suffix) - Bytes(extension), length = 0, used = 0;
        while (length < stem.Length) {
            int step = char.IsHighSurrogate(stem[length]) && length + 1 < stem.Length ? 2 : 1;
            used += Bytes(stem.Substring(length, step));
            if (used > allowed) break;
            length += step;
        }
        if (length < stem.Length) stem = stem.Substring(0, length).TrimEnd('.', ' ');
        return stem + suffix + extension;
    }

    private static int Bytes(string text) => Encoding.UTF8.GetByteCount(text);

    private static string Unsupported(string name) => "The name '" + name + "' cannot be used on this platform.";

    private static string Join(string parent, string name) => parent.Length == 0 ? name : parent + "/" + name;

    internal string Key(string path) => FoldsNames ? path.Normalize(NormalizationForm.FormC) : path;
}
