using OfficeIMO.Pdf;

/// <summary>Helpers for tests that compare a document before and after an in-place edit.</summary>
internal static class PdfEditTestExtensions {
    /// <summary>Applies an in-place edit to a copy of the document and returns the edited copy; the source stays unchanged.</summary>
    public static PdfDocument Edited(this PdfDocument document, Action<PdfDocument> edit) {
        PdfDocument copy = PdfDocument.LoadSnapshot(document.GetBytesForOperation(), document.ReadOptions);
        edit(copy);
        return copy;
    }

    /// <summary>Opens the output bytes an editor produced.</summary>
    public static PdfDocument ToDocument(this IPdfEditOutput result) =>
        PdfDocument.LoadSnapshot(result.PdfBytes, result.EditReadOptions);

    /// <summary>Sets document information on a document and returns it, for chained test fixtures.</summary>
    public static PdfDocument WithInfo(this PdfDocument document, string? title = null, string? author = null, string? subject = null, string? keywords = null) {
        document.UpdateProperties(new PdfDocumentProperties { Title = title, Author = author, Subject = subject, Keywords = keywords });
        return document;
    }
}
