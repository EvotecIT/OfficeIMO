namespace OfficeIMO.Pdf;

/// <summary>Creates a bounded, object-number-independent identity for an annotation dictionary graph.</summary>
internal static class PdfRedactionAnnotationIdentity {
    private const int MaxDepth = 64;
    private const int MaxNodes = 16_384;

    internal static string Compute(
        PdfDictionary annotation,
        Dictionary<int, PdfIndirectObject> objects,
        IReadOnlyDictionary<int, string> stableReferenceLabels,
        Func<PdfDictionary, string, bool>? includeEntry = null) {
        using var fingerprint = new PdfObjectGraphFingerprint(
            objects,
            MaxDepth,
            MaxNodes,
            stableReferenceLabels: stableReferenceLabels, includeDictionaryEntry: includeEntry);
        fingerprint.AppendRoot(annotation);
        return Convert.ToBase64String(fingerprint.Complete());
    }
}
