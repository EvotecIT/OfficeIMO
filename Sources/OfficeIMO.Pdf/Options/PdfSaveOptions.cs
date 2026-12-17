namespace OfficeIMO.Pdf;

/// <summary>Controls native PDF output and destination replacement.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>: a save that would drop
/// content from the document throws, and <see cref="OfficeLossPolicy.Report"/> writes it anyway.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written file. PDF saves report no progress and format no
/// culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/>
/// must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options that refuse loss.</summary>
    public PdfSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Encrypts this output after native fidelity validation. Null preserves existing security.</summary>
    /// <remarks>The input must be unencrypted and must not retain PDF/A, PDF/X or electronic-invoice identification. Use Security.Reencrypt with the current owner password to change existing security. This option does not change the live document's security configuration.</remarks>
    [PowerForge.Fluent.NoFluent]
    public PdfStandardEncryptionOptions? Encryption { get; set; }

    [PowerForge.Fluent.FluentMutator]
    internal void SetEncryption(PdfStandardEncryptionOptions? value) => Encryption = value;

    /// <summary>Creates an independent copy of these settings.</summary>
    public PdfSaveOptions Clone() => (PdfSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PdfSaveOptions { Encryption = Encryption?.Clone() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PDF");
        if (Progress != null) throw new ArgumentException("PDF saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    internal bool AcceptsLoss => LossPolicy == OfficeLossPolicy.Report;

    internal static PdfSaveOptions CreateEffective(PdfSaveOptions? options) {
        PdfSaveOptions effective = options?.Clone() ?? new PdfSaveOptions();
        effective.Validate();
        return effective;
    }

    internal void EnsureWithinOutputLimit(long bytes) {
        if (bytes > MaxOutputBytes) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The PDF output is " + bytes.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " bytes, more than MaxOutputBytes (" + MaxOutputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture) + ") allows.", MaxOutputBytes, bytes);
        }
    }
}
