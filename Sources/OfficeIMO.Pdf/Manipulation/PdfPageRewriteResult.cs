namespace OfficeIMO.Pdf;

/// <summary>A page rewrite and its original-to-output object-number mapping.</summary>
public sealed class PdfPageRewriteResult {
    private readonly PdfDocument _document;

    internal PdfPageRewriteResult(PdfDocument document, IReadOnlyDictionary<int, int> objectNumberMap) {
        _document = document;
        ObjectNumberMap = new System.Collections.ObjectModel.ReadOnlyDictionary<int, int>(objectNumberMap.ToDictionary(pair => pair.Key, pair => pair.Value));
    }

    /// <summary>Rewritten PDF bytes.</summary>
    public byte[] Bytes => _document.ToBytes();

    /// <summary>Mapping for retained original objects. Newly generated objects have no original key.</summary>
    public IReadOnlyDictionary<int, int> ObjectNumberMap { get; }

    /// <summary>The rewritten document, opened with the source read options.</summary>
    public PdfDocument ToDocument() => _document;
}
