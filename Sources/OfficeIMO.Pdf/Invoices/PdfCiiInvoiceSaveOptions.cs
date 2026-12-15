namespace OfficeIMO.Pdf;

/// <summary>Controls how CII invoice XML is saved.</summary>
/// <remarks>
/// A save writes the stored XML bytes unchanged, so <see cref="OfficeOutputOptions.LossPolicy"/> has nothing to refuse.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// limits the XML. Invoice saves report no progress and format no culture-dependent values, so
/// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class PdfCiiInvoiceSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options that refuse loss.</summary>
    public PdfCiiInvoiceSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Creates an independent copy.</summary>
    public PdfCiiInvoiceSaveOptions Clone() => (PdfCiiInvoiceSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (PdfCiiInvoiceSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("CII invoice");
        if (Progress != null) throw new ArgumentException("CII invoice saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    internal static PdfCiiInvoiceSaveOptions Snapshot(PdfCiiInvoiceSaveOptions? options) {
        PdfCiiInvoiceSaveOptions copy = options?.Clone() ?? new PdfCiiInvoiceSaveOptions();
        copy.Validate();
        return copy;
    }
}
