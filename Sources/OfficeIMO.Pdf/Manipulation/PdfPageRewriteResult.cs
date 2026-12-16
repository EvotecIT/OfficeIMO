namespace OfficeIMO.Pdf;

/// <summary>The original-to-output object-number mapping of a page rewrite applied to a document.</summary>
public sealed class PdfPageRewriteResult {
    private readonly PdfDocument _document;

    internal PdfPageRewriteResult(PdfDocument document, IReadOnlyDictionary<int, int> objectNumberMap) {
        _document = document;
        ObjectNumberMap = new System.Collections.ObjectModel.ReadOnlyDictionary<int, int>(objectNumberMap.ToDictionary(pair => pair.Key, pair => pair.Value));
    }

    /// <summary>Mapping for retained original objects. Newly generated objects have no original key.</summary>
    public IReadOnlyDictionary<int, int> ObjectNumberMap { get; }

    internal PdfDocument ToDocument() => _document;
}
