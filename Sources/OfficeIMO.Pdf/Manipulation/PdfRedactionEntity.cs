namespace OfficeIMO.Pdf;

/// <summary>Value-free evidence for a recognized identifier in a selected area.</summary>
public sealed class PdfRedactionEntity {
    internal PdfRedactionEntity(string scheme, double confidence) {
        Scheme = scheme;
        Confidence = confidence;
    }

    /// <summary>Registered scheme identifier.</summary>
    public string Scheme { get; }

    /// <summary>Recognition confidence from zero to one.</summary>
    public double Confidence { get; }
}
