using OfficeIMO.Visio;

namespace OfficeIMO.Reader.Visio;

/// <summary>
/// Projects an already loaded Visio document into the shared OfficeIMO reader model.
/// </summary>
public static class VisioDocumentReaderExtensions {
    /// <summary>
    /// Converts an already loaded Visio document into the shared structured read result without serializing and reopening it.
    /// </summary>
    public static OfficeDocumentReadResult ReadDocument(
        this VisioDocument document,
        string? sourceName = null,
        ReaderOptions? options = null,
        ReaderVisioOptions? formatOptions = null,
        CancellationToken cancellationToken = default) {
        ReaderOptions effectiveReaderOptions =
            DocumentReaderEngine.NormalizeOptions(options);
        return VisioReaderAdapter.ReadDocument(
            document,
            sourceName,
            effectiveReaderOptions,
            formatOptions,
            cancellationToken);
    }
}
