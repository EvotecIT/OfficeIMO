using OfficeIMO.Internal;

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

    /// <summary>Returned for a refused file; the materializer leaves the attachment without a payload and reports it.</summary>
    internal static readonly OneNoteBinaryPayload Refused = OneNoteBinaryPayload.FromBytes(Array.Empty<byte>());

    /// <summary>
    /// Resolves attachment files from the onefiles folder. A file whose final target, links included, is outside that
    /// folder is refused, as is a file <see cref="OneNoteLoadOptions.ExternalFilePathFilter"/> refuses. The filter is
    /// asked again about the file each open actually reached, so a link swapped in after the first check is refused too.
    /// </summary>
    internal static Func<string, OneNoteBinaryPayload?>? CreateResolver(OneNoteLoadOptions options, string? sectionPath) {
        if (options.ExternalFileResolver != null) return options.ExternalFileResolver;
        string? folder = options.ExternalFileFolder ?? (sectionPath == null ? null : FolderFor(sectionPath));
        if (folder == null) return null;
        folder = Path.GetFullPath(folder);
        Func<string, bool>? filter = options.ExternalFilePathFilter;
        string? physicalFolder = null;
        return Limit(name => {
            string path = Path.Combine(folder, name);
            if (filter != null && !filter(path)) return Refused;
            if (!File.Exists(path)) return null;
            long length;
            try {
                physicalFolder ??= PhysicalFolder(folder, options.ExternalFileFolder == null);
                using (FileStream stream = Open(path, physicalFolder, filter)) length = stream.Length;
            } catch (InvalidDataException) {
                return Refused;
            } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) {
                return null;
            }
            // Over the per-file limit: not opened again, so a file that grew later cannot pass the limit.
            if (length > options.MaxAssetBytes) return null;
            string root = physicalFolder;
            return OneNoteBinaryPayload.FromStreamFactory(() => {
                try {
                    return Open(path, root, filter);
                } catch (InvalidDataException exception) {
                    // The file was replaced by a link after the section was read.
                    throw new UnauthorizedAccessException("The attachment file " + name + " now resolves outside the onefiles folder or the allowed paths.", exception);
                }
            }, length);
        }, options);
    }

    /// <summary>
    /// Applies <see cref="OneNoteLoadOptions.MaxAssetBytes"/> and <see cref="OneNoteLoadOptions.MaxTotalAssetBytes"/> to
    /// attachment files: a file over either limit is left unresolved. Each file is resolved and counted once.
    /// </summary>
    internal static Func<string, OneNoteBinaryPayload?> Limit(Func<string, OneNoteBinaryPayload?> resolver, OneNoteLoadOptions options) {
        var resolved = new Dictionary<string, OneNoteBinaryPayload?>(StringComparer.OrdinalIgnoreCase);
        long total = 0;
        return name => {
            if (resolved.TryGetValue(name, out OneNoteBinaryPayload? known)) return known;
            OneNoteBinaryPayload? payload = resolver(name);
            if (payload != null && !ReferenceEquals(payload, Refused)) {
                long length = payload.Length ?? 0;
                if (payload.Length == null || length > options.MaxAssetBytes || total > options.MaxTotalAssetBytes - length) {
                    payload = null;
                } else {
                    total += length;
                }
            }
            resolved[name] = payload;
            return payload;
        };
    }

    /// <summary>
    /// The folder a file must resolve into. The default onefiles folder is taken beside the section's physical
    /// directory, so a onefiles folder that is itself a link to somewhere else is refused too.
    /// </summary>
    private static string PhysicalFolder(string folder, bool besideSection) {
        if (!OfficePathIdentity.SupportsPhysicalIdentity) return folder;
        if (!besideSection) return OfficePathIdentity.ResolvePhysicalPath(folder);
        string parent = Path.GetDirectoryName(folder) ?? folder;
        return Path.Combine(OfficePathIdentity.ResolvePhysicalPath(parent), Path.GetFileName(folder));
    }

    /// <summary>
    /// Opens the file's final target, only when it is inside <paramref name="physicalFolder"/> and
    /// <paramref name="filter"/> approves the file the open reached.
    /// </summary>
    /// <exception cref="InvalidDataException">The final target is outside the folder or the filter refused it.</exception>
    private static FileStream Open(string path, string physicalFolder, Func<string, bool>? filter) {
        if (!OfficePathIdentity.SupportsPhysicalIdentity) {
            return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
        }
        string target = OfficePathIdentity.ResolvePhysicalPath(path);
        if (!OfficePathIdentity.IsSameOrDescendant(target, physicalFolder)) {
            throw new InvalidDataException("The attachment file resolves outside the onefiles folder.");
        }
        // The open refuses a link swapped in after the check and verifies the opened file is still inside the folder.
        FileStream stream = OfficePathIdentity.OpenRegularFileForRead(target, physicalFolder, 81920,
            FileShare.Read | FileShare.Delete, out string opened);
        bool allowed;
        try {
            allowed = filter == null || filter(opened);
        } catch {
            stream.Dispose();
            throw;
        }
        if (!allowed) {
            stream.Dispose();
            throw new InvalidDataException("The attachment file resolves outside the allowed paths.");
        }
        return stream;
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
