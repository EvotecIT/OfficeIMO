namespace OfficeIMO.Pdf;

/// <summary>What filling a form does with a value for a read-only field.</summary>
public enum PdfReadOnlyFieldHandling {
    /// <summary>Fills the field. Read-only only stops people from typing into it.</summary>
    Fill,
    /// <summary>Keeps the current value and reports the field.</summary>
    Skip,
    /// <summary>Rejects the values before the document changes.</summary>
    Reject
}
