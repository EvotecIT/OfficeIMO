namespace OfficeIMO.Pdf;

/// <summary>
/// Base exception for encrypted PDFs that cannot be opened because of how they are encrypted. A missing or wrong password or
/// recipient certificate throws <see cref="OfficePasswordException"/> instead.
/// </summary>
public class PdfEncryptionException : NotSupportedException {
    /// <summary>Creates a PDF encryption exception.</summary>
    public PdfEncryptionException(string message) : base(message) {
    }
}

/// <summary>Thrown when a PDF uses an encryption mode that OfficeIMO.Pdf does not support yet.</summary>
public sealed class PdfUnsupportedEncryptionException : PdfEncryptionException {
    /// <summary>Creates an unsupported-encryption exception.</summary>
    public PdfUnsupportedEncryptionException(string message) : base(message) {
    }
}
