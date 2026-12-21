using System.Runtime.InteropServices;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Chooses extraction paths under <see cref="ArchiveExtractionOptions.UnsupportedMembers"/>.</summary>
internal sealed partial class ArchivePaths {
    private const int MaxSegmentBytes = 255;
    private const string Taken = "Another member already uses this path.";
    private static readonly bool Windows = RuntimeInformation.IsOSPlatform(OSPlatform.Windows);
    private static readonly bool FoldsNames = Windows || RuntimeInformation.IsOSPlatform(OSPlatform.OSX);
    private static readonly StringComparer Names = FoldsNames ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;

    // Every claimed path with its spelling, the folder behind each authored folder and why its name changed, the last
    // number given to a repeated name, and the members that moved (null when left out).
    private readonly Dictionary<string, string> _claimed = new(Names);
    private readonly Dictionary<string, (string Path, string? Reason)> _folders = new(Names);
    private readonly Dictionary<string, int> _numbers = new(Names);
    private readonly Dictionary<string, string?> _moved = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _authored = new(StringComparer.Ordinal);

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
        if (kind == ArchiveEntryKind.Special)
            return Adjust(path, kind, null, "Device, FIFO and socket records are not extracted.");

        string? reason = null;
        int slash = path.LastIndexOf('/');
        string? target = slash < 0 ? string.Empty : Folder(path.Substring(0, slash), ref reason);
        if (target != null) target = kind == ArchiveEntryKind.Directory
            ? Folder(target, path.Substring(slash + 1), ref reason) : Claim(target, path.Substring(slash + 1), folder: false, ref reason);
        if (target != null) CheckLimits(target);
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
    /// follow their folder.</summary>
    internal string? Locate(string authored) {
        if (_moved.TryGetValue(authored, out string? moved)) return moved;
        string current = string.Empty;
        if (authored.Length == 0) return current;
        foreach (string part in authored.Split('/')) {
            string path = Join(current, part);
            current = _folders.TryGetValue(Key(Join(current, Portable(part, Windows))), out var folder) ? folder.Path : path;
        }
        return current;
    }

    internal void ReportLeftOut(string path, ArchiveEntryKind kind, string reason) =>
        _limits.Adjusted.Add(new ArchiveExtractionAdjustment(path, kind, null, reason));

    private string? Adjust(string authored, ArchiveEntryKind kind, string? target, string reason) {
        ChargeIndex(authored, target?.Length ?? 0);
        // A repeated name keeps meaning the member that has it.
        if (!_moved.ContainsKey(authored) && !(_claimed.TryGetValue(Key(authored), out string? holder) && holder == authored && !_authored.ContainsKey(authored)))
            _moved.Add(authored, target);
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
        string key = Key(Join(parent, Portable(name, Windows)));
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
        string portable = Portable(name, Windows);
        if (portable != name) {
            reason = Unsupported(name);
            if (!rename) return null;
        }
        string path = Join(parent, portable), key = Key(path);
        if (_claimed.ContainsKey(key)) {
            reason = Taken;
            if (!rename) return null;
            string first = key;
            if (!_numbers.TryGetValue(first, out int number)) {
                number = 1;
                ChargeIndex(first, 0);
            }
            do {
                path = Join(parent, Fit(portable, " (" + (++number).ToString(System.Globalization.CultureInfo.InvariantCulture) + ")", folder));
                key = Key(path);
            } while (_claimed.ContainsKey(key));
            _numbers[first] = number;
        }
        ChargeIndex(key, path.Length);
        _claimed.Add(key, path);
        return path;
    }

    /// <summary>A valid name for the target platform, or <paramref name="name"/> itself when it already is one.</summary>
    internal static string Portable(string name, bool windows) {
        if (name.Length == 0) return "_";
        if (windows) {
            char[] text = name.Select(character => character < 32 || ":<>\"|?*".IndexOf(character) >= 0 ? '_' : character).ToArray();
            if (text[text.Length - 1] is '.' or ' ') text[text.Length - 1] = '_';
            name = new string(text);
            int dot = name.IndexOf('.');
            string device = (dot < 0 ? name : name.Substring(0, dot)).TrimEnd(' ');
            if (IsDevice(device)) name = device + "_" + name.Substring(device.Length);
        }
        return Fit(name, string.Empty, folder: false);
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

    private static string Key(string path) => FoldsNames ? path.Normalize(NormalizationForm.FormC) : path;
}
