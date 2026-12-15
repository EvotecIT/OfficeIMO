using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates portable Cabinet-based <c>.onepkg</c> notebook archives.</summary>
internal static class OneNotePackageWriter {
    /// <summary>Serializes a complete notebook to <c>.onepkg</c> bytes, validating the read-back when requested.</summary>
    internal static byte[] Serialize(OneNoteNotebook notebook, OneNoteSaveOptions effective) {
        OneNoteNotebookSerializationPlan plan = OneNoteNotebookSerializationPlan.Create(notebook, effective);
        byte[] data = OneNoteCabinetArchiveWriter.Write(plan.Entries, effective.MaxOutputBytes, effective.PackageCompression);
        if (effective.ValidateRoundTrip) {
            using (var stream = new MemoryStream(data, false)) {
                OneNoteLoadOptions readBack = OneNoteWriterValidation.CreateReaderOptions(effective, effective.MaxOutputBytes);
                readBack.ContinueOnSectionError = false;
                readBack.IncludeRecycleBin = true;
                readBack.MaxSectionGroupDepth = Math.Max(OneNoteLoadOptions.DefaultMaxSectionGroupDepth, effective.MaxSectionGroupDepth);
                readBack.MaxPackageEntries = effective.MaxPackageEntries;
                readBack.MaxPackageExpandedBytes = effective.MaxOutputBytes;
                readBack.MaxPackageEntryBytes = effective.MaxOutputBytes;
                OneNoteNotebook reopened = OneNotePackageReader.Read(stream, "notebook.onepkg", readBack);
                if (!reopened.IsContentComplete) {
                    throw new OneNoteFormatException("ONENOTE_WRITE_PACKAGE_READBACK",
                        "The generated package did not reopen as a complete notebook.");
                }
            }
        }
        return data;
    }
}
