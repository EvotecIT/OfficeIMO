namespace OfficeIMO.Invoicing;

/// <summary>Controls how <see cref="InvoiceSourceDocument"/> XML is saved.</summary>
/// <remarks>
/// A save writes the stored XML unchanged, so <see cref="OfficeOutputOptions.LossPolicy"/> has nothing to refuse.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// limits the XML. Invoice saves report no progress and format no culture-dependent values, so
/// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class InvoiceSourceSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options that refuse loss.</summary>
    public InvoiceSourceSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Creates an independent copy.</summary>
    public InvoiceSourceSaveOptions Clone() => (InvoiceSourceSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (InvoiceSourceSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Invoice XML");
        if (Progress != null) throw new ArgumentException("Invoice XML saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    internal static InvoiceSourceSaveOptions Snapshot(InvoiceSourceSaveOptions? options) {
        InvoiceSourceSaveOptions copy = options?.Clone() ?? new InvoiceSourceSaveOptions();
        copy.Validate();
        return copy;
    }
}
