using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates native desktop or FSSHTTP package-store <c>.one</c> section files.</summary>
internal static class OneNoteSectionWriter {
    /// <summary>Serializes a section to a new byte array.</summary>
    public static byte[] Write(OneNoteSection section, OneNoteSaveOptions? options = null) => Write(section, options, null);

    private static byte[] Write(OneNoteSection section, OneNoteSaveOptions? options, OneNoteExternalFileSink? externalFiles) {
        ArgumentNullException.ThrowIfNull(section);
        OneNoteSaveOptions effective = OneNoteSaveOptions.Snapshot(options);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder(
            effective.MaxOutputBytes,
            effective.PreserveUnknownData,
            effective.MaxPageRelationshipDepth,
            effective.MaxContentDepth,
            effective.MaxInkPathValues, effective.IdentitySeed, effective.GeneratedTimestampUtc).BuildSection(section);
        byte[] data = OneNoteGraphSerializer.Write(graph, effective, section.StorageFormat, null, externalFiles);
        if (effective.ValidateRoundTrip) {
            using (var stream = new MemoryStream(data, false)) {
                OneNoteLoadOptions readerOptions = OneNoteWriterValidation.CreateReaderOptions(effective, effective.MaxOutputBytes);
                readerOptions.ExternalFileResolver = externalFiles?.CreateResolver();
                OneNoteSection roundTrip = OneNoteSectionReader.Read(stream, readerOptions);
                OneNoteWriteRoundTripValidator.ValidateSection(section, roundTrip);
            }
        }
        return data;
    }

    /// <summary>Serializes a section to a caller-owned writable stream.</summary>
    public static void Write(OneNoteSection section, Stream destination, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("The destination stream must be writable.", nameof(destination));
        byte[] data = Write(section, options);
        OfficeStreamWriter.WriteAllBytes(destination, data);
    }

    /// <summary>
    /// Serializes a section to a file; an existing file is handled by <see cref="OfficeOutputOptions.FileConflict"/>. Payloads at or above
    /// <see cref="OneNoteSaveOptions.ExternalFileMinimumBytes"/> are written to the section's onefiles folder first.
    /// </summary>
    public static void Write(OneNoteSection section, string path, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length == 0) throw new ArgumentException("Path cannot be empty.", nameof(path));
        OneNoteSaveOptions settings = OneNoteSaveOptions.Snapshot(options);
        long? externalMinimum = settings.ExternalFileMinimumBytes;
        OneNoteExternalFileSink? externalFiles = externalMinimum.HasValue ? new OneNoteExternalFileSink(externalMinimum.Value) : null;
        byte[] data = Write(section, settings, externalFiles);
        string fullPath = Path.GetFullPath(path);
        string folder = OneNoteExternalFiles.FolderFor(fullPath);
        if (externalFiles != null && RenameChangedFiles(section, folder, externalFiles)) {
            externalFiles = new OneNoteExternalFileSink(externalMinimum!.Value);
            data = Write(section, settings, externalFiles);
        }
        if (externalFiles != null && externalFiles.Files.Count > 0) {
            Directory.CreateDirectory(folder);
            foreach (KeyValuePair<string, byte[]> file in externalFiles.Files) {
                byte[] bytes = file.Value;
                OfficeFileCommit.WriteAtomically(Path.Combine(folder, file.Key), stream => stream.Write(bytes, 0, bytes.Length));
            }
        }
        OfficeFileCommit.WriteAtomically(fullPath, stream => stream.Write(data, 0, data.Length), default, settings.ConflictPolicy());
    }

    /// <summary>
    /// Gives a new file-data identity to each attachment whose file already exists in the onefiles folder with other
    /// bytes. The section on disk still references that file, so overwriting it would change that section's attachment
    /// even if this save then fails. Returns true when the section has to be serialized again.
    /// </summary>
    private static bool RenameChangedFiles(OneNoteSection section, string folder, OneNoteExternalFileSink externalFiles) {
        var changed = new Dictionary<Guid, Guid>();
        foreach (KeyValuePair<string, byte[]> file in externalFiles.Files) {
            string existing = Path.Combine(folder, file.Key);
            if (!File.Exists(existing) || !OneNoteExternalFiles.TryParseName(file.Key, out Guid id)) continue;
            if (new FileInfo(existing).Length != file.Value.LongLength || !File.ReadAllBytes(existing).SequenceEqual(file.Value)) {
                changed[id] = Guid.NewGuid();
            }
        }
        if (changed.Count == 0) return false;
        foreach (OneNotePage page in section.Pages) RenameChangedFiles(page, changed);
        return true;
    }

    private static void RenameChangedFiles(OneNotePage page, Dictionary<Guid, Guid> changed) {
        foreach (OneNoteElement element in OneNoteElementTraversal.Enumerate(page)) {
            if (element is OneNoteBinaryElement binary) Rename(binary, changed);
            if (element is OneNoteEmbeddedFile { Icon: { } icon }) Rename(icon, changed);
        }
        foreach (OneNotePage conflict in page.ConflictPages) RenameChangedFiles(conflict, changed);
        foreach (OneNotePage version in page.VersionHistory) RenameChangedFiles(version, changed);
    }

    private static void Rename(OneNoteBinaryElement binary, Dictionary<Guid, Guid> changed) {
        if (binary.PayloadFileDataId is Guid id && changed.TryGetValue(id, out Guid renamed)) binary.PayloadFileDataId = renamed;
    }
}
