using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed class PdfPageSoftMaskResource {
    public PdfPageSoftMaskResource(PdfStream group, OfficeSoftMaskMode mode, OfficeColor backdropColor, bool hasByteExactBackdrop, bool isIsolated, bool hasExplicitGroupColorSpace, PdfDictionary? parentResources = null, byte[]? transferTable = null, bool isKnockout = false) {
        Group = group;
        Mode = mode;
        BackdropColor = backdropColor;
        HasByteExactBackdrop = hasByteExactBackdrop;
        IsIsolated = isIsolated;
        HasExplicitGroupColorSpace = hasExplicitGroupColorSpace;
        ParentResources = parentResources;
        TransferTable = transferTable;
        IsKnockout = isKnockout;
    }

    /// <summary>The /TR transfer function sampled at 256 mask values, or null for the identity.</summary>
    public byte[]? TransferTable { get; }

    public PdfStream Group { get; }

    public OfficeSoftMaskMode Mode { get; }

    public OfficeColor BackdropColor { get; }

    public bool HasByteExactBackdrop { get; }

    public bool IsIsolated { get; }

    public bool HasExplicitGroupColorSpace { get; }

    /// <summary>Whether each element of the mask replaces the ones it covers.</summary>
    public bool IsKnockout { get; }

    internal PdfDictionary? ParentResources { get; }
}
