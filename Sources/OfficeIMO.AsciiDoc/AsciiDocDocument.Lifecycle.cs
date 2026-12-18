namespace OfficeIMO.AsciiDoc;

public sealed partial class AsciiDocDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.AsciiDoc;

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static AsciiDocDocument Create(System.IO.Stream stream, AsciiDocCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty editable AsciiDoc document associated with a path, without writing it.</summary>
    /// <param name="path">The file that <see cref="Save(AsciiDocSaveOptions?, CancellationToken)"/> writes.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static AsciiDocDocument Create(string path, AsciiDocCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        AsciiDocDocument document = Create(options);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Releases the document without saving. The in-memory model owns no external resources.</summary>
    public void Dispose() {
    }
}
