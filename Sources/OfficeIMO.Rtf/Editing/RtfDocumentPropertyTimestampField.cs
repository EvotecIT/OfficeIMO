namespace OfficeIMO.Rtf;

/// <summary>
/// Timestamp fields in the RTF document information destination supported by the lossless editor.
/// </summary>
public enum RtfDocumentPropertyTimestampField {
    /// <summary>Document creation timestamp.</summary>
    Created,

    /// <summary>Document modification timestamp (<c>revtim</c>).</summary>
    Modified,

    /// <summary>Document print timestamp (<c>printim</c>).</summary>
    LastPrinted,

    /// <summary>Document backup timestamp.</summary>
    BackedUp
}
