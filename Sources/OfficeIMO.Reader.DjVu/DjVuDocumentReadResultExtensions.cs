using OfficeIMO.DjVu;

namespace OfficeIMO.Reader.DjVu;

/// <summary>Projects an already owned DjVu document for the shared Reader and OCR pipeline.</summary>
public static class DjVuDocumentReadResultExtensions {
    /// <summary>Returns stored text, display geometry and optional raster assets without reloading the source or running OCR.</summary>
    public static OfficeDocumentReadResult ReadDocument(this DjVuDocument document, string? sourceName = null,
        ReaderOptions? options = null, ReaderDjVuOptions? formatOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        var reader = options ?? ReaderOptions.CreateSafeIngestion();
        string name = sourceName ?? "document.djvu";
        return DjVuReaderAdapter.Project(document, new OfficeDocumentSource { Path = name,
            SourceId = DocumentReaderEngine.BuildSourceId(name), SourceHash = reader.ComputeHashes ? document.SourceSha256 : null,
            LengthBytes = document.SourceLengthBytes },
            reader, (formatOptions ?? new ReaderDjVuOptions()).Clone(), cancellationToken);
    }
}
