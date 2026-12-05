namespace OfficeIMO.Pdf;

/// <summary>How the active cross-reference entry for an indirect object differs from the signed revision.</summary>
public enum PdfSignatureRevisionChangeKind {
    /// <summary>The latest revision selects an object absent from the signed revision.</summary>
    Added,
    /// <summary>The latest revision no longer selects an object present in the signed revision.</summary>
    Removed,
    /// <summary>The latest revision selects a different definition of the object.</summary>
    Replaced
}

/// <summary>A difference between the selected object definitions in two PDF revisions.</summary>
public sealed class PdfSignatureRevisionChange {
    internal PdfSignatureRevisionChange(int objectNumber, PdfSignatureRevisionChangeKind kind,
        IReadOnlyList<int> signedPages, IReadOnlyList<int> currentPages, string? signedField, string? currentField, bool isAnnotation) {
        ObjectNumber = objectNumber;
        Kind = kind;
        SignedPages = signedPages;
        CurrentPages = currentPages;
        SignedField = signedField;
        CurrentField = currentField;
        IsAnnotation = isAnnotation;
    }

    /// <summary>Number of the indirect object whose selected definition changed.</summary>
    public int ObjectNumber { get; }
    /// <summary>Kind of change in the selected definition.</summary>
    public PdfSignatureRevisionChangeKind Kind { get; }
    /// <summary>Pages directly associated with the object in the signed revision, numbered from one.</summary>
    public IReadOnlyList<int> SignedPages { get; }
    /// <summary>Pages directly associated with the object in the current revision, numbered from one.</summary>
    public IReadOnlyList<int> CurrentPages { get; }
    /// <summary>Fully qualified form field name for a field or widget in the signed revision, when known.</summary>
    public string? SignedField { get; }
    /// <summary>Fully qualified form field name for a field or widget in the current revision, when known.</summary>
    public string? CurrentField { get; }
    /// <summary>True when the object is attached to a page as an annotation in either revision.</summary>
    public bool IsAnnotation { get; }
}
