using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Characters a path segment made from a mail or folder name keeps.</summary>
internal enum EmailStoreSegmentCharacters {
    /// <summary>Letters, digits, combining marks, symbols such as emoji, and <c>-_.</c>.</summary>
    Token,
    /// <summary>As <see cref="Token"/>, and spaces.</summary>
    Spaced,
    /// <summary>Everything that file systems allow in a directory name.</summary>
    Folder
}

internal sealed class EmailStoreExportPathBuilder {
    internal const int MaximumPortableComponentBytes = 255;
    internal const int AtomicTemporarySuffixBytes = 37;

    private readonly string _root;
    private readonly IReadOnlyDictionary<string, EmailStoreFolderInfo> _folders;
    private readonly bool _preserveHierarchy;

    internal bool PreservesHierarchy => _preserveHierarchy;
    private readonly Dictionary<string, string> _paths = new Dictionary<string, string>(StringComparer.Ordinal);

    internal EmailStoreExportPathBuilder(string root, IEnumerable<EmailStoreFolderInfo> folders,
        bool preserveHierarchy) {
        _root = root;
        _folders = folders.ToDictionary(item => item.Id.Value, StringComparer.Ordinal);
        _preserveHierarchy = preserveHierarchy;
    }

    internal string GetItemPath(EmailStoreItemReference reference, string? subject, EmailFileFormat format) {
        return GetItemPath(reference, subject, GetExtension(format));
    }

    internal string GetItemPath(EmailStoreItemReference reference, string? subject, string extension) {
        string directory = GetItemDirectory(reference);
        string fixedSuffix = string.Concat(".", GetStableHash(reference.Id.Value), extension);
        int availableBytes = MaximumPortableComponentBytes - AtomicTemporarySuffixBytes -
            Encoding.UTF8.GetByteCount("__") - Encoding.UTF8.GetByteCount(fixedSuffix);
        int stableIdBytes = Math.Min(96, availableBytes - Encoding.UTF8.GetByteCount("item"));
        string stableId = SanitizeSegmentByUtf8Bytes(reference.Id.Value, 48, stableIdBytes, "id");
        int baseNameBytes = availableBytes - Encoding.UTF8.GetByteCount(stableId);
        string baseName = EscapeDeviceName(SanitizeSegmentByUtf8Bytes(subject, 96, baseNameBytes - 1, "item"));
        return Path.Combine(directory,
            string.Concat(baseName, "__", stableId, fixedSuffix));
    }

    internal string GetItemDirectory(EmailStoreItemReference reference) {
        string directory = _preserveHierarchy ? GetFolderPath(reference.FolderId.Value) : _root;
        if (reference.IsAssociated) directory = Path.Combine(directory, "_associated");
        if (reference.IsOrphaned) directory = Path.Combine(directory, "_recovered");
        return directory;
    }

    internal string GetFolderPath(string folderId) {
        if (_paths.TryGetValue(folderId, out string? existing)) return existing;
        var segments = new Stack<string>();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        string? currentId = folderId;
        string basePath = _root;
        while (currentId != null) {
            if (_paths.TryGetValue(currentId, out string? cachedPath)) {
                basePath = cachedPath;
                break;
            }
            if (!visited.Add(currentId)) {
                segments.Push(string.Concat("folder-cycle__", GetStableHash(currentId)));
                basePath = _root;
                break;
            }
            if (!_folders.TryGetValue(currentId, out EmailStoreFolderInfo? folder)) {
                segments.Push(string.Concat("unknown-folder__", GetStableHash(currentId)));
                basePath = _root;
                break;
            }
            string fixedSuffix = string.Concat("__", GetStableHash(folder.Id.Value));
            segments.Push(string.Concat(GetFolderSegment(folder.Name,
                MaximumPortableComponentBytes - Encoding.UTF8.GetByteCount(fixedSuffix)), fixedSuffix));
            currentId = folder.ParentId?.Value;
        }
        while (segments.Count > 0) basePath = Path.Combine(basePath, segments.Pop());
        _paths[folderId] = basePath;
        return basePath;
    }

    /// <summary>
    /// Directory name for a folder, without anything that makes it unique. It equals the folder name when every
    /// supported file system can hold that.
    /// </summary>
    internal static string GetFolderSegment(string name, int maximumBytes) =>
        EscapeDeviceName(SanitizeSegmentByUtf8Bytes(name, 80, maximumBytes - 1, "folder", EmailStoreSegmentCharacters.Folder));

    /// <summary>Tells which name a folder got when a directory cannot have its own.</summary>
    internal static EmailStoreDiagnostic? DescribeRenamedFolder(string name, string segment, string path) =>
        string.Equals(name, segment, StringComparison.Ordinal) ? null : new EmailStoreDiagnostic(
            "EMAIL_STORE_EXPORT_FOLDER_RENAMED",
            string.Concat("The folder '", name, "' was written as '", segment, "', because a directory cannot have its name on every system or another folder already uses it."),
            OfficeDiagnosticSeverity.Information, path);

    private static string GetExtension(EmailFileFormat format) =>
        format == EmailFileFormat.Eml ? ".eml"
        : format == EmailFileFormat.OutlookMsg ? ".msg"
        : format == EmailFileFormat.OutlookTemplate ? ".oft"
        : ".tnef";

    /// <summary>
    /// Turns a mail or folder name into one path segment that Windows, macOS and Linux accept. Characters that are not
    /// allowed become an underscore.
    /// </summary>
    internal static string SanitizeSegmentByUtf8Bytes(string? value, int maximumLength,
        int maximumBytes, string fallback, EmailStoreSegmentCharacters characters = EmailStoreSegmentCharacters.Token) {
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumBytes, 1);
        if (string.IsNullOrWhiteSpace(value)) return fallback;
        var builder = new StringBuilder(Math.Min(value!.Length, maximumLength));
        int bytes = 0;
        bool previousReplacement = false;
        for (int index = 0; index < value.Length;) {
            int width = char.IsHighSurrogate(value[index]) && index + 1 < value.Length && char.IsLowSurrogate(value[index + 1]) ? 2 : 1;
            bool allowed = IsAllowedInSegment(value, index, characters);
            if (!allowed && previousReplacement) {
                index += width;
                continue;
            }
            int units = allowed ? width : 1;
            int encodedBytes = !allowed ? 1 : width == 2 ? 4 : value[index] <= 0x7F ? 1 : value[index] <= 0x7FF ? 2 : 3;
            if (builder.Length + units > maximumLength || bytes > maximumBytes - encodedBytes) break;
            if (allowed) builder.Append(value, index, width);
            else builder.Append('_');
            previousReplacement = !allowed;
            bytes += encodedBytes;
            index += width;
        }
        string result = builder.ToString().Trim(' ', '.');
        return string.IsNullOrEmpty(result) ? fallback : result;
    }

    private static bool IsAllowedInSegment(string value, int index, EmailStoreSegmentCharacters characters) {
        char character = value[index];
        if (character < 0x80) {
            if (char.IsLetterOrDigit(character) || character is '-' or '_' or '.') return true;
            if (character == ' ') return characters != EmailStoreSegmentCharacters.Token;
            return characters == EmailStoreSegmentCharacters.Folder && character is > ' ' and < (char)0x7F &&
                "<>:\"/\\|?*".IndexOf(character) < 0;
        }
        // The joiners shape Indic and Persian words and combine emoji. Other format characters can disguise a name.
        if (character is '\u200C' or '\u200D') return true;
        switch (CharUnicodeInfo.GetUnicodeCategory(value, index)) {
            case UnicodeCategory.Control:
            case UnicodeCategory.Format:
            case UnicodeCategory.Surrogate:
            case UnicodeCategory.LineSeparator:
            case UnicodeCategory.ParagraphSeparator:
            case UnicodeCategory.OtherNotAssigned when !char.IsSurrogate(character):
                return false;
            case UnicodeCategory.SpaceSeparator:
            case UnicodeCategory.ConnectorPunctuation:
            case UnicodeCategory.DashPunctuation:
            case UnicodeCategory.OpenPunctuation:
            case UnicodeCategory.ClosePunctuation:
            case UnicodeCategory.InitialQuotePunctuation:
            case UnicodeCategory.FinalQuotePunctuation:
            case UnicodeCategory.OtherPunctuation:
            case UnicodeCategory.CurrencySymbol:
            case UnicodeCategory.MathSymbol:
            case UnicodeCategory.ModifierSymbol:
                return characters == EmailStoreSegmentCharacters.Folder;
            default:
                // Letters, digits, combining marks and symbols such as emoji.
                return true;
        }
    }

    /// <summary>
    /// Windows reserves device names such as CON, AUX, NUL, COM1 and LPT1 whatever extension follows, so
    /// <c>Aux.mbox</c> cannot be created there. Such names get a leading underscore on every platform, keeping the
    /// tree portable.
    /// </summary>
    internal static string EscapeDeviceName(string name) {
        int dot = name.IndexOf('.');
        string stem = (dot < 0 ? name : name.Substring(0, dot)).TrimEnd(' ').ToUpperInvariant();
        bool reserved = stem is "CON" or "PRN" or "AUX" or "NUL" or "CONIN$" or "CONOUT$" ||
            stem.Length == 4 && (stem.StartsWith("COM", StringComparison.Ordinal) || stem.StartsWith("LPT", StringComparison.Ordinal)) &&
            (stem[3] is >= '0' and <= '9' or '\u00B9' or '\u00B2' or '\u00B3');
        return reserved ? "_" + name : name;
    }

    internal static string GetStableHash(string value) {
        ArgumentNullException.ThrowIfNull(value);
        ulong hash = 14695981039346656037UL;
        foreach (byte item in Encoding.UTF8.GetBytes(value)) {
            hash ^= item;
            hash *= 1099511628211UL;
        }
        return hash.ToString("x16", CultureInfo.InvariantCulture);
    }
}
