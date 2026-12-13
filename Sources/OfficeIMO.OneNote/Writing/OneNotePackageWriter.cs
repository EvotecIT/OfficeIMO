using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates portable Cabinet-based <c>.onepkg</c> notebook archives.</summary>
public static class OneNotePackageWriter {
    /// <summary>Serializes a complete notebook to a new <c>.onepkg</c> byte array.</summary>
    public static byte[] Write(OneNoteNotebook notebook, OneNoteSaveOptions? options = null) =>
        OfficeReportDelivery.Complete(options, "ONEPKG", () => Serialize(notebook, OneNoteSaveOptions.Snapshot(options)));

    private static byte[] Serialize(OneNoteNotebook notebook, OneNoteSaveOptions effective) {
        OneNoteNotebookSerializationPlan plan = OneNoteNotebookSerializationPlan.Create(notebook, effective);
        byte[] data = OneNoteCabinetArchiveWriter.Write(plan.Entries, effective.MaxOutputBytes, effective.PackageCompression);
        if (effective.ValidateRoundTrip) {
            using (var stream = new MemoryStream(data, false)) {
                OneNoteNotebook reopened = OneNotePackageReader.Read(stream, "notebook.onepkg", new OneNoteNotebookReaderOptions {
                    ContinueOnSectionError = false,
                    IncludeRecycleBin = true,
                    MaxSectionGroupDepth = Math.Max(
                        OneNoteNotebookReaderOptions.DefaultMaxSectionGroupDepth,
                        effective.MaxSectionGroupDepth),
                    MaxPackageEntries = effective.MaxPackageEntries,
                    MaxPackageExpandedBytes = effective.MaxOutputBytes,
                    MaxPackageEntryBytes = effective.MaxOutputBytes,
                    OneNoteOptions = OneNoteWriterValidation.CreateReaderOptions(effective, effective.MaxOutputBytes)
                });
                if (!reopened.IsContentComplete) {
                    throw new OneNoteFormatException("ONENOTE_WRITE_PACKAGE_READBACK",
                        "The generated package did not reopen as a complete notebook.");
                }
            }
        }
        return data;
    }

    /// <summary>Serializes a complete notebook to a caller-owned stream.</summary>
    public static void Write(OneNoteNotebook notebook, Stream destination, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("The destination stream must be writable.", nameof(destination));
        OfficeReportDelivery.Complete(options, "ONEPKG", () =>
            OfficeStreamWriter.WriteAllBytes(destination, Serialize(notebook, OneNoteSaveOptions.Snapshot(options))));
    }

    /// <summary>Serializes a complete notebook to a <c>.onepkg</c> file.</summary>
    public static void Write(OneNoteNotebook notebook, string path, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        OneNoteSaveOptions settings = OneNoteSaveOptions.Snapshot(options);
        OfficeReportDelivery.Complete(options, "ONEPKG", () => {
            byte[] data = Serialize(notebook, settings);
            OfficeFileCommit.WriteAtomically(Path.GetFullPath(path), stream => stream.Write(data, 0, data.Length), default, settings.ConflictPolicy());
        });
    }
}
