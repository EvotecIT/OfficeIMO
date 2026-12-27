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
    // repeated name, and the authored path of each member and folder that moved, by its key.
    private readonly HashSet<string> _claimed;
    private readonly Dictionary<string, (string Path, string? Reason)> _folders;
    private readonly Dictionary<string, int> _numbers;
    private readonly Dictionary<string, string> _authored;
    // Only when links are created: what each authored path names, by exact name, and the paths of links by key.
    private readonly Dictionary<string, Holder> _holders = new(StringComparer.Ordinal);
    private readonly HashSet<string> _links;

    /// <summary>One thing an archive path names, with the next one in archive order. A path has at most one holder of each
    /// kind, and hard and symbolic links count as one kind.</summary>
    private sealed class Holder {
        internal Holder(ArchiveEntryKind kind, string? path) { Kind = kind; Path = path; }
        internal ArchiveEntryKind Kind { get; }
        /// <summary>Where it was extracted, or null when it was left out.</summary>
        internal string? Path { get; set; }
        internal Holder? Next { get; set; }
    }

    /// <summary>The path one member is extracted to, or null when it is not selected, is left out or names the archive's root. Unless the policy is
    /// <see cref="ArchiveUnsupportedMember.Fail"/>, a member that is not selected does not reserve its name.</summary>
    internal string? Select(string authored, ArchiveEntryKind kind = ArchiveEntryKind.File) {
        if (kind == ArchiveEntryKind.Directory && IsRoot(authored)) return null;
        if (_limits.UnsupportedMembers == ArchiveUnsupportedMember.Fail) {
            string portable = kind == ArchiveEntryKind.Directory ? AddDirectory(authored) : Add(authored);
            return _limits.Select(portable, kind) ? portable : null;
        }
        _limits.LinkPlan.Names = this;
        string path = WithoutDotSegments(authored);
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
        string? target = kind == ArchiveEntryKind.Directory ? Folder(path, ref reason)
            : slash < 0 ? string.Empty : Folder(path.Substring(0, slash), ref reason);
        if (target != null && kind != ArchiveEntryKind.Directory) target = Claim(target, path.Substring(slash + 1), folder: false, ref reason);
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
    internal string AuthoredPath(string path) => _authored.TryGetValue(Key(path), out string? authored) ? authored : path;

    /// <summary>Where an authored path is after extraction, or null when what it names was left out. It means the first
    /// member or folder extracted for it, but a hard link means a folder only when nothing else has the path. A path that
    /// the archive does not list follows its folder, and leads nowhere when its name is not allowed or went to a member
    /// that moved.</summary>
    internal string? Locate(string authored, bool hardLink) {
        if (_holders.TryGetValue(authored, out Holder? holder)) {
            if (hardLink && (holder.Kind != ArchiveEntryKind.Directory || holder.Next != null)) {
                while (holder != null && (holder.Path == null || holder.Kind == ArchiveEntryKind.Directory)) holder = holder.Next;
                return holder?.Path;
            }
            while (holder.Path == null && holder.Next != null) holder = holder.Next;
            return holder.Path;
        }
        string current = string.Empty;
        if (authored.Length == 0) return current;
        bool usable = true;
        int end = 0;
        foreach (string part in authored.Split('/')) {
            end += part.Length;
            string path = Join(current, part);
            bool folder = _folders.TryGetValue(Key(path), out var known);
            usable &= folder || Portable(part, _windows) == part
                && (!_authored.TryGetValue(Key(path), out string? moved) || Names.Equals(Key(moved), Key(authored.Substring(0, end))));
            current = folder ? known.Path : path;
            end++;
        }
        return usable ? current : null;
    }

    /// <summary>Whether the archive lists an authored path, itself or as the folder of a member.</summary>
    internal bool Lists(string authored) => _holders.ContainsKey(authored);

    /// <summary>Whether an authored path means a link, created or not, rather than a file or folder that came first.</summary>
    internal bool IsLink(string authored) {
        if (!_holders.TryGetValue(authored, out Holder? holder)) return _links.Contains(Key(authored));
        while (holder.Path == null && holder.Kind != ArchiveEntryKind.SymbolicLink && holder.Next != null) holder = holder.Next;
        return holder.Kind == ArchiveEntryKind.SymbolicLink;
    }

    /// <summary>Forgets a link that is not created after all.</summary>
    internal void Drop(string path) {
        if (!_holders.TryGetValue(AuthoredPath(path), out Holder? holder)) return;
        for (; holder != null; holder = holder.Next) if (holder.Path == path) holder.Path = null;
    }

    /// <summary>Remembers where a member or folder went for the links that name it.</summary>
    private void Place(string authored, ArchiveEntryKind kind, string? target) {
        if (_limits.Links != ArchiveExtractionLink.Create) return;
        if (kind == ArchiveEntryKind.HardLink) kind = ArchiveEntryKind.SymbolicLink;
        if (kind == ArchiveEntryKind.SymbolicLink && _links.Add(Key(authored))) ChargeIndex(authored, 0);
        if (!_holders.TryGetValue(authored, out Holder? holder)) _holders.Add(authored, new Holder(kind, target));
        else {
            while (holder.Kind != kind && holder.Next != null) holder = holder.Next;
            if (holder.Kind == kind) return;
            holder.Next = new Holder(kind, target);
        }
        ChargeIndex(authored, 0);
    }

    internal void ReportLeftOut(string path, ArchiveEntryKind kind, string reason) =>
        _limits.Adjusted.Add(new ArchiveExtractionAdjustment(path, kind, null, reason));

    private string? Adjust(string authored, ArchiveEntryKind kind, string? target, string reason) {
        ChargeIndex(authored, target?.Length ?? 0);
        if (target != null) _authored[Key(target)] = authored;
        _limits.Adjusted.Add(new ArchiveExtractionAdjustment(authored, kind, target, reason));
        return target;
    }

    /// <summary>The folder for an authored folder path, claimed on first use, or null when it cannot be created.</summary>
    private string? Folder(string authored, ref string? reason) {
        string? current = string.Empty;
        for (int start = 0, end; start <= authored.Length; start = end + 1) {
            end = authored.IndexOf('/', start);
            if (end < 0) end = authored.Length;
            if (current != null) current = Folder(current, authored, start, end, ref reason);
            // What is below a folder that was left out is left out too.
            if (current == null) Place(authored.Substring(0, end), ArchiveEntryKind.Directory, null);
        }
        return current;
    }

    private string? Folder(string parent, string authored, int start, int end, ref string? reason) {
        string name = authored.Substring(start, end - start);
        if (Portable(name, _windows) != name) {
            reason = Unsupported(name);
            if (_limits.UnsupportedMembers == ArchiveUnsupportedMember.Skip) return null;
        }
        // Folders are the same when their authored names are, so two that only share a replacement name stay apart.
        string key = Key(Join(parent, name)), full = authored.Substring(0, end);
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
            if (path != full && _limits.Links == ArchiveExtractionLink.Create) {
                ChargeIndex(path, 0);
                _authored[Key(path)] = full;
            }
        }
        // A folder can have several spellings, and links can use each of them.
        Place(full, ArchiveEntryKind.Directory, folder.Path);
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
