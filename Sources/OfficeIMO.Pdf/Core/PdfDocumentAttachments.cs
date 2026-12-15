namespace OfficeIMO.Pdf;

/// <summary>Existing-document embedded and associated file editing operations.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfDocumentAttachments {
    private readonly PdfDocument _document;
    internal PdfDocumentAttachments(PdfDocument document) { _document = document; }
    /// <summary>Extracts every embedded or associated file payload.</summary>
    public IReadOnlyList<PdfExtractedAttachment> Extract(PdfLoadOptions? readOptions = null) =>
        _document.Reader.Attachments(readOptions);
    /// <summary>Extracts one selected attachment without decoding unrelated payloads.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
    public PdfExtractedAttachment Extract(PdfAttachmentInfo attachment, long maxDecodedBytes,
        System.Threading.CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        Guard.NotNull(attachment, nameof(attachment));
        PdfReadDocument document = _document.GetReadDocument(_document.ReadOptions, cancellationToken);
        IReadOnlyList<PdfExtractedAttachment> selected = PdfAttachmentExtractor.ExtractAttachments(
            document,
            candidate => candidate.FileSpecObjectNumber == attachment.FileSpecObjectNumber &&
                         candidate.EmbeddedFileObjectNumber == attachment.EmbeddedFileObjectNumber &&
                         string.Equals(candidate.Name, attachment.Name, StringComparison.Ordinal) &&
                         string.Equals(candidate.FileName, attachment.FileName, StringComparison.Ordinal) &&
                         string.Equals(candidate.Source, attachment.Source, StringComparison.Ordinal),
            maxDecodedBytes,
            maxDecodedBytesPerAttachment: maxDecodedBytes,
            maxSelectedAttachments: 1,
            requireSuccessfulDecoding: true,
            cancellationToken: cancellationToken);
        return selected.Count == 1 ? selected[0] : throw new KeyNotFoundException("The selected PDF attachment is no longer present.");
    }
    /// <summary>Attempts to extract attachment payloads, returning preflight diagnostics when blocked or failed.</summary>
    internal PdfOperationResult<IReadOnlyList<PdfExtractedAttachment>> ExtractResult(PdfLoadOptions? readOptions = null) =>
        _document.Reader.AttachmentsResult(readOptions);
    /// <summary>Applies a transactional attachment collection edit.</summary>
    public PdfAttachmentEditResult Edit(Action<PdfAttachmentEditSession> edit) => _document.ApplyEdit(PdfAttachmentEditor.Edit(_document.GetBytesForOperation(), edit, _document.ReadOptions), nameof(Edit));
    /// <summary>Adds one attachment.</summary>
    public PdfAttachmentEditResult Add(PdfEmbeddedFile attachment) => _document.ApplyEdit(PdfAttachmentEditor.Add(_document.GetBytesForOperation(), attachment, _document.ReadOptions), nameof(Add));
    /// <summary>Replaces one attachment by file name.</summary>
    public PdfAttachmentEditResult Replace(string fileName, PdfEmbeddedFile replacement) => _document.ApplyEdit(PdfAttachmentEditor.Replace(_document.GetBytesForOperation(), fileName, replacement, _document.ReadOptions), nameof(Replace));
    /// <summary>Renames one attachment.</summary>
    public PdfAttachmentEditResult Rename(string fileName, string newFileName) => _document.ApplyEdit(PdfAttachmentEditor.Rename(_document.GetBytesForOperation(), fileName, newFileName, _document.ReadOptions), nameof(Rename));
    /// <summary>Removes one attachment.</summary>
    public PdfAttachmentEditResult Remove(string fileName) => _document.ApplyEdit(PdfAttachmentEditor.Remove(_document.GetBytesForOperation(), fileName, _document.ReadOptions), nameof(Remove));
    /// <summary>Removes one selected attachment by its source object identity.</summary>
    public PdfAttachmentEditResult Remove(PdfAttachmentInfo attachment) => _document.ApplyEdit(PdfAttachmentEditor.Edit(_document.GetBytesForOperation(), session => session.Remove(attachment), _document.ReadOptions), nameof(Remove));
}
