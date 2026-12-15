using OfficeIMO.Xps;

namespace OfficeIMO.Reader.Xps;

/// <summary>Projects an already loaded native document into the shared Reader envelope.</summary>
public static class XpsDocumentReaderExtensions {
    /// <summary>Reads literal Unicode, native semantics and page identity without saving and reopening the source.</summary>
    /// <remarks>Package limits apply when loading; already loaded documents use their existing native limits. No package source hash is inferred for a mutable loaded document.</remarks>
    public static OfficeDocumentReadResult ReadDocument(this XpsDocument document, string? sourceName = null,
        ReaderOptions? options = null, ReaderXpsOptions? formatOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        var effective = DocumentReaderEngine.NormalizeOptions(options);
        using var scope = ReaderReadScope.Enter(effective);
        string name = string.IsNullOrWhiteSpace(sourceName) ? document.Format == XpsFormat.OpenXps ? "document.oxps" : "document.xps" : sourceName!;
        return ReaderReadScope.Complete(XpsReaderAdapter.Project(document,
            new OfficeDocumentSource { Path = name, SourceId = DocumentReaderEngine.BuildPortableSourceId(name) }, effective,
            (formatOptions ?? new ReaderXpsOptions()).Clone(), cancellationToken));
    }
}
