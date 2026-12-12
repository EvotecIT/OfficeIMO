using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates native offline <c>.onetoc2</c> table-of-contents files.</summary>
public static class OneNoteTableOfContentsWriter {
    /// <summary>Serializes the root notebook hierarchy to a new byte array.</summary>
    public static byte[] Write(OneNoteNotebook notebook, OneNoteSaveOptions? options = null) =>
        OneNoteNotebookSerializationPlan.CreateRootTableOfContents(notebook, OneNoteSaveOptions.Snapshot(options));

    /// <summary>Serializes the root notebook hierarchy to a caller-owned stream.</summary>
    public static void Write(OneNoteNotebook notebook, Stream destination, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("The destination stream must be writable.", nameof(destination));
        byte[] data = Write(notebook, options);
        OfficeStreamWriter.WriteAllBytes(destination, data);
    }

    /// <summary>Serializes the root notebook hierarchy to a file.</summary>
    public static void Write(OneNoteNotebook notebook, string path, OneNoteSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        OneNoteSaveOptions settings = OneNoteSaveOptions.Snapshot(options);
        byte[] data = Write(notebook, settings);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.WriteAtomically(fullPath, stream => stream.Write(data, 0, data.Length), default, settings.ConflictPolicy());
    }
}
