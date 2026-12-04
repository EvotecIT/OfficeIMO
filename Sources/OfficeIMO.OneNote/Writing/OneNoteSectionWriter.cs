using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates native desktop or FSSHTTP package-store <c>.one</c> section files.</summary>
internal static class OneNoteSectionWriter {
    /// <summary>Serializes a section to a new byte array.</summary>
    public static byte[] Write(OneNoteSection section, OneNoteSaveOptions? options = null) => Write(section, options, null);

    private static byte[] Write(OneNoteSection section, OneNoteSaveOptions? options, OneNoteExternalFileSink? externalFiles) {
        ArgumentNullException.ThrowIfNull(section);
        OneNoteSaveOptions effective = options ?? new OneNoteSaveOptions();
        OneNoteWriterValidation.ValidateSectionOptions(effective);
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
        destination.Write(data, 0, data.Length);
    }

    /// <summary>
    /// Serializes a section to a file, replacing an existing file. Payloads at or above
    /// <see cref="OneNoteSaveOptions.ExternalFileMinimumBytes"/> are written to the section's onefiles folder first.
    /// </summary>
    public static void Write(OneNoteSection section, string path, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length == 0) throw new ArgumentException("Path cannot be empty.", nameof(path));
        long? externalMinimum = options?.ExternalFileMinimumBytes;
        OneNoteExternalFileSink? externalFiles = externalMinimum.HasValue ? new OneNoteExternalFileSink(externalMinimum.Value) : null;
        byte[] data = Write(section, options, externalFiles);
        string fullPath = Path.GetFullPath(path);
        if (externalFiles != null && externalFiles.Files.Count > 0) {
            string folder = OneNoteExternalFiles.FolderFor(fullPath);
            Directory.CreateDirectory(folder);
            foreach (KeyValuePair<string, byte[]> file in externalFiles.Files) {
                byte[] bytes = file.Value;
                OfficeFileCommit.WriteAtomically(Path.Combine(folder, file.Key), stream => stream.Write(bytes, 0, bytes.Length));
            }
        }
        OfficeFileCommit.WriteAtomically(fullPath, stream => stream.Write(data, 0, data.Length));
    }
}
