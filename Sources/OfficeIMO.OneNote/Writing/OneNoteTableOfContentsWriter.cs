using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates native offline <c>.onetoc2</c> table-of-contents files.</summary>
internal static class OneNoteTableOfContentsWriter {
    /// <summary>Serializes the root notebook hierarchy to a new byte array.</summary>
    internal static byte[] Write(OneNoteNotebook notebook, OneNoteSaveOptions? options = null) =>
        OneNoteNotebookSerializationPlan.CreateRootTableOfContents(notebook, OneNoteSaveOptions.Snapshot(options));

    /// <summary>Serializes the root notebook hierarchy to a file.</summary>
    internal static void Write(OneNoteNotebook notebook, string path, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        OneNoteSaveOptions settings = OneNoteSaveOptions.Snapshot(options);
        byte[] data = OneNoteNotebookSerializationPlan.CreateRootTableOfContents(notebook, settings);
        OfficeFileCommit.WriteAtomically(Path.GetFullPath(path), stream => stream.Write(data, 0, data.Length), default, settings.ConflictPolicy());
    }
}
