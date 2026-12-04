namespace OfficeIMO.OneNote;

/// <summary>
/// Attachments OneNote stores outside a section, as <c>{guid}.onebin</c> files in the section's
/// <c>&lt;name&gt;_onefiles</c> folder (MS-ONESTORE <c>&lt;file&gt;</c> file-data references).
/// </summary>
internal static class OneNoteExternalFiles {
    internal const string ReferencePrefix = "<file>";
    internal const string Extension = ".onebin";

    internal static string FolderFor(string sectionPath) =>
        Path.Combine(Path.GetDirectoryName(sectionPath) ?? string.Empty, Path.GetFileNameWithoutExtension(sectionPath) + "_onefiles");

    internal static string NameFor(Guid id) => id.ToString("D") + Extension;

    /// <summary>Accepts only a bare <c>{uuid}.onebin</c> name, so a reference cannot leave the folder.</summary>
    internal static bool TryParseName(string name, out Guid id) {
        id = Guid.Empty;
        return name.EndsWith(Extension, StringComparison.OrdinalIgnoreCase)
            && Guid.TryParseExact(name.Substring(0, name.Length - Extension.Length), "D", out id);
    }

    internal static Func<string, OneNoteBinaryPayload?>? CreateResolver(OneNoteLoadOptions options, string? sectionPath) {
        if (options.ExternalFileResolver != null) return options.ExternalFileResolver;
        string? folder = options.ExternalFileFolder ?? (sectionPath == null ? null : FolderFor(sectionPath));
        if (folder == null) return null;
        long maxBytes = options.MaxAssetBytes;
        Func<string, bool>? filter = options.ExternalFilePathFilter;
        return name => {
            string path = Path.GetFullPath(Path.Combine(folder, name));
            if (filter != null && !filter(path)) {
                return OneNoteBinaryPayload.FromStreamFactory(
                    () => throw new UnauthorizedAccessException("The attachment file " + name + " is outside the folders this reader may open."),
                    null);
            }
            var file = new FileInfo(path);
            if (!file.Exists || file.Length > maxBytes) return null;
            long length = file.Length;
            return OneNoteBinaryPayload.FromStreamFactory(
                () => new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete),
                length);
        };
    }
}

/// <summary>Collects attachments a desktop write stores in the onefiles folder instead of inside the section.</summary>
internal sealed class OneNoteExternalFileSink {
    private readonly long _minimumBytes;

    internal OneNoteExternalFileSink(long minimumBytes) {
        _minimumBytes = minimumBytes;
    }

    internal Dictionary<string, byte[]> Files { get; } = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Returns the <c>{uuid}.onebin</c> name when the payload is large enough to store outside the section.</summary>
    internal string? TryAdd(Guid id, byte[] payload) {
        if (payload.LongLength < _minimumBytes) return null;
        string name = OneNoteExternalFiles.NameFor(id);
        Files[name] = payload;
        return name;
    }

    internal Func<string, OneNoteBinaryPayload?> CreateResolver() =>
        name => Files.TryGetValue(name, out byte[]? bytes) ? OneNoteBinaryPayload.FromBytes(bytes) : null;
}
