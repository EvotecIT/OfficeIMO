using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Loads a desktop <c>.one</c> section into the typed OfficeIMO.OneNote model.</summary>
internal static class OneNoteSectionReader {
    /// <summary>Reads a section from a file path.</summary>
    public static OneNoteSection Read(string path, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length == 0) throw new ArgumentException("Path cannot be empty.", nameof(path));
        if (!File.Exists(path)) throw new FileNotFoundException("The OneNote file does not exist.", path);
        OneNoteLoadOptions effective = options ?? new OneNoteLoadOptions();
        string fullPath = Path.GetFullPath(path);
        OneNoteSection section;
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) {
            section = Read(stream, options, OneNoteExternalFiles.CreateResolver(effective, fullPath), cancellationToken);
        }
        section.SourcePath = fullPath;
        if (string.IsNullOrWhiteSpace(section.Name)) section.Name = Path.GetFileNameWithoutExtension(path);
        return section;
    }

    /// <summary>Reads a section from a caller-owned seekable stream.</summary>
    public static OneNoteSection Read(Stream stream, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.OneNote, () => Read(stream, options, null, cancellationToken));

    /// <summary>Reads a section from a stream, resolving onefiles attachments through <paramref name="externalFiles"/>.</summary>
    internal static OneNoteSection Read(Stream stream, OneNoteLoadOptions? options, Func<string, OneNoteBinaryPayload?>? externalFiles,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteLoadOptions effective = options ?? new OneNoteLoadOptions();
        Stream? unwrapped = OneNoteLabelContainer.TryUnwrap(stream, effective, out string? labelInfo);
        try {
            OneNoteRevisionStore store = OneNoteRevisionStoreReader.Read(unwrapped ?? stream, options);
            cancellationToken.ThrowIfCancellationRequested();
            OneNoteSection section = OneNoteSemanticMapper.MapSection(store, effective, externalFiles ?? OneNoteExternalFiles.CreateResolver(effective, null));
            section.SensitivityLabelInfo = labelInfo;
            return section;
        } finally {
            unwrapped?.Dispose();
        }
    }
}
