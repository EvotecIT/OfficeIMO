namespace OfficeIMO.Pdf;

/// <summary>Existing-document bookmark editing operations.</summary>
public sealed class PdfDocumentBookmarks {
    private readonly PdfDocument _document;
    internal PdfDocumentBookmarks(PdfDocument document) { _document = document; }
    /// <summary>Applies a transactional bookmark edit while observing cancellation before and after the edit callback.</summary>
    public PdfBookmarkEditResult Edit(Action<PdfBookmarkEditSession> edit, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfBookmarkEditor.Edit(_document.GetBytesForOperation(cancellationToken), edit, _document.ReadOptions, cancellationToken), nameof(Edit), cancellationToken);
    /// <summary>Reports unresolved bookmark destinations.</summary>
    public IReadOnlyList<PdfBookmarkValidationIssue> Validate(CancellationToken cancellationToken = default) =>
        PdfBookmarkEditor.Validate(_document.GetBytesForOperation(cancellationToken), _document.ReadOptions, cancellationToken);
}
