using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates native offline <c>.onetoc2</c> table-of-contents files.</summary>
public static class OneNoteTableOfContentsWriter {
    /// <summary>Serializes the root notebook hierarchy to a new byte array.</summary>
    public static byte[] Write(OneNoteNotebook notebook, OneNoteSaveOptions? options = null) =>
        OfficeReportDelivery.Complete(options, "ONETOC2", () =>
            OneNoteNotebookSerializationPlan.CreateRootTableOfContents(notebook, OneNoteSaveOptions.Snapshot(options)));

    /// <summary>Serializes the root notebook hierarchy to a caller-owned stream.</summary>
    public static void Write(OneNoteNotebook notebook, Stream destination, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("The destination stream must be writable.", nameof(destination));
        OfficeReportDelivery.Complete(options, "ONETOC2", () =>
            OfficeStreamWriter.WriteAllBytes(destination, OneNoteNotebookSerializationPlan.CreateRootTableOfContents(notebook, OneNoteSaveOptions.Snapshot(options))));
    }

    /// <summary>Serializes the root notebook hierarchy to a file.</summary>
    public static void Write(OneNoteNotebook notebook, string path, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        OneNoteSaveOptions settings = OneNoteSaveOptions.Snapshot(options);
        OfficeReportDelivery.Complete(options, "ONETOC2", () => {
            byte[] data = OneNoteNotebookSerializationPlan.CreateRootTableOfContents(notebook, settings);
            OfficeFileCommit.WriteAtomically(Path.GetFullPath(path), stream => stream.Write(data, 0, data.Length), default, settings.ConflictPolicy());
        });
    }
}
