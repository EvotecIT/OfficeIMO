namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>
    /// Inspects authenticated page geometry and permissions for viewing without decoding logical page content
    /// and without requiring content-copy permission. Use <see cref="Read"/> or <see cref="Inspect(CancellationToken)"/> for content
    /// and catalog facts. This does not change mutation or extraction policy.
    /// </summary>
    public PdfDocumentViewInfo InspectForViewing(CancellationToken cancellationToken = default) =>
        InspectForViewing(ReadOptions, cancellationToken);

    internal PdfDocumentViewInfo InspectForViewing(PdfLoadOptions? options, CancellationToken cancellationToken = default) {
        var snapshot = GetReadSnapshot(options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadDocument document = snapshot.Document;
        bool canExtractText = PdfPermissionAuthorization.CanExtractText(document.Security, snapshot.Options.PermissionPolicy);
        bool canExtractContent = PdfPermissionAuthorization.CanExtractContent(document.Security, snapshot.Options.PermissionPolicy);
        var pages = new List<PdfPageInfo>(document.Pages.Count);
        for (int index = 0; index < document.Pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfReadPage page = document.Pages[index];
            var size = page.GetPageSizeInPoints();
            pages.Add(new PdfPageInfo(index + 1, size.Width, size.Height, page.RotationDegrees, page.GetGeometry()));
        }
        return new PdfDocumentViewInfo(pages.AsReadOnly(), document.Security, canExtractText, canExtractContent);
    }
}
