namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    private string? ReadAnnotationUri(PdfDictionary? action, CancellationToken cancellationToken) {
        if (action?.Get<PdfName>("S")?.Name != "URI") return null;
        string? uri = (ResolveObject(action.Items.TryGetValue("URI", out var target) ? target : null) as PdfStringObj)?.UriValue;
        return Guard.IsUriAction(uri, cancellationToken) ? uri : null;
    }
}
