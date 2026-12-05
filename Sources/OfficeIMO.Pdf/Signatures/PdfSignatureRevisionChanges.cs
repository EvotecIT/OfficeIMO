namespace OfficeIMO.Pdf;

/// <summary>Structural comparison of a signature's byte-range revision with the current PDF.</summary>
public sealed class PdfSignatureRevisionChanges {
    internal PdfSignatureRevisionChanges(long signedByteLength, int? certificationLevel,
        bool catalogReferenceChanged, bool informationReferenceChanged,
        PdfSignatureMutationPermissionStatus permission, IReadOnlyList<PdfSignatureRevisionChange> objects) {
        SignedByteLength = signedByteLength;
        DocMdpPermissionLevel = certificationLevel;
        CatalogReferenceChanged = catalogReferenceChanged;
        InformationReferenceChanged = informationReferenceChanged;
        Permission = permission;
        Objects = objects;
    }

    /// <summary>Exclusive end of the signature's byte range.</summary>
    public long SignedByteLength { get; }
    /// <summary>Permission level declared by this certification signature in its signed revision, when readable.</summary>
    public int? DocMdpPermissionLevel { get; }
    /// <summary>True when the current trailer selects a different document catalog.</summary>
    public bool CatalogReferenceChanged { get; }
    /// <summary>True when the current trailer selects a different document information dictionary.</summary>
    public bool InformationReferenceChanged { get; }
    /// <summary>Whether structural evidence rules out the changes under the declared certification level, or leaves permission indeterminate.</summary>
    public PdfSignatureMutationPermissionStatus Permission { get; }
    /// <summary>Object definitions selected at the two endpoints. Intermediate updates can select other definitions.</summary>
    public IReadOnlyList<PdfSignatureRevisionChange> Objects { get; }
}
