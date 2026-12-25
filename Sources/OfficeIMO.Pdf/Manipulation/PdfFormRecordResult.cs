namespace OfficeIMO.Pdf;

/// <summary>What happened to one record when a form template was filled from many.</summary>
public sealed class PdfFormRecordResult {
    internal PdfFormRecordResult(int recordIndex, PdfDocument? document, Exception? error, IReadOnlyList<PdfConversionWarning> diagnostics) {
        RecordIndex = recordIndex;
        Document = document;
        Error = error;
        Diagnostics = diagnostics;
    }

    /// <summary>Zero-based position of the record in the source sequence.</summary>
    public int RecordIndex { get; }
    /// <summary>The filled copy of the template, or null when the record could not be used.</summary>
    public PdfDocument? Document { get; }
    /// <summary>Why the record could not be used, or null when it was.</summary>
    public Exception? Error { get; }
    /// <summary>Whether the template was filled with this record.</summary>
    public bool Succeeded => Error is null;
    /// <summary>Notes about this record only: values that were left out, required fields that stay empty and text the fonts could not show.</summary>
    public IReadOnlyList<PdfConversionWarning> Diagnostics { get; }
}
