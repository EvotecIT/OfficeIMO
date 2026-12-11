namespace OfficeIMO.Pdf;

/// <summary>What rendered PDF page images are for.</summary>
public enum PdfImageTarget {
    /// <summary>On-screen viewing and general image export. Every annotation with an appearance is painted.</summary>
    Display = 0,
    /// <summary>Printing. Only annotations marked for printing are painted, and the document's printing permission is checked.</summary>
    Print = 1
}
