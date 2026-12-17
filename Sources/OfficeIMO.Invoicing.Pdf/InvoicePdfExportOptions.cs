using OfficeIMO.Pdf;

namespace OfficeIMO.Invoicing.Pdf;

/// <summary>Controls how a captured invoice is written to PDF.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written PDF; without it an invoice stops at
/// <see cref="PdfInvoiceDocument.DefaultMaxGeneratedOutputBytes"/>. The invoice formats its own labels and reports no progress,
/// so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class InvoicePdfExportOptions : OfficeOutputOptions {
    private PdfCreateOptions _pdfOptions = new PdfCreateOptions();

    /// <summary>
    /// PDF writer settings, such as fonts, page setup, compliance and the generated page limit. Supply embedded fonts here.
    /// Supported hybrid profiles are PDF/A-3a, PDF/A-3b and PDF/A-3u, optionally with PDF/UA-1.
    /// </summary>
    public PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// True (the default) attaches the exact CII XML as a Factur-X/ZUGFeRD hybrid invoice. False creates a presentation-only PDF,
    /// which rejects PDF options that carry Factur-X/ZUGFeRD metadata, compliance settings or a <c>factur-x.xml</c> attachment.
    /// </summary>
    public bool EmbedInvoiceXml { get; set; } = true;

    /// <summary>Creates an independent copy of these settings.</summary>
    public InvoicePdfExportOptions Clone() => (InvoicePdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new InvoicePdfExportOptions { PdfOptions = PdfOptions.Clone(), EmbedInvoiceXml = EmbedInvoiceXml };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Invoice to PDF");
        if (Progress != null) throw new ArgumentException("Invoice to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        if (PdfOptions.MaxGeneratedOutputBytes != null)
            throw new ArgumentException("Set MaxOutputBytes on InvoicePdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
    }

    internal static InvoicePdfExportOptions CreateEffective(InvoicePdfExportOptions? options) {
        InvoicePdfExportOptions effective = (options ?? new InvoicePdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }
}
