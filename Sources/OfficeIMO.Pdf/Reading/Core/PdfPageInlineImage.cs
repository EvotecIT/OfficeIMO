namespace OfficeIMO.Pdf;

internal sealed class PdfPageInlineImage {
    public PdfPageInlineImage(string resourceName, PdfStream stream) {
        ResourceName = resourceName;
        Stream = stream;
    }

    public string ResourceName { get; }

    public PdfStream Stream { get; }

    private int _directStreamIdentity;

    /// <summary>Hash of the image, never zero. Most passes over a page do not need it, so it is computed on first use.</summary>
    public int DirectStreamIdentity {
        get {
            if (_directStreamIdentity == 0) _directStreamIdentity = PdfDirectStreamIdentity.Compute(Stream);
            return _directStreamIdentity;
        }
    }
}
