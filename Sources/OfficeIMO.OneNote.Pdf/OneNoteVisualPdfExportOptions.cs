namespace OfficeIMO.OneNote.Pdf;

/// <summary>Controls visual-preserving PDF generated from the native OneNote page canvas.</summary>
/// <remarks>
/// The route reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/>
/// and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class OneNoteVisualPdfExportOptions : OfficeOutputOptions {
    private OneNotePageRenderingOptions _pageRendering = new OneNotePageRenderingOptions();
    private OfficeIMO.Pdf.PdfCreateOptions _pdfOptions = new OfficeIMO.Pdf.PdfCreateOptions();

    /// <summary>
    /// PDF generation settings, including metadata, encryption and compliance requirements. The notebook or section name
    /// is the title when <see cref="OfficeIMO.Pdf.PdfCreateOptions.Metadata"/> has none. Pages are neutral unless
    /// <see cref="OfficeIMO.Pdf.PdfCreateOptions.Theme"/> is set. Set the output byte limit on
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/>, not on <see cref="OfficeIMO.Pdf.PdfCreateOptions.MaxGeneratedOutputBytes"/>.
    /// </summary>
    public OfficeIMO.Pdf.PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Page rendering options shared with image and HTML export. The shared settings of this
    /// <see cref="OneNoteVisualPdfExportOptions"/> (loss policy, file conflict, culture, progress and output byte limit)
    /// replace the ones on this nested object for the call.
    /// </summary>
    public OneNotePageRenderingOptions PageRendering {
        get => _pageRendering;
        set => _pageRendering = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OneNoteVisualPdfExportOptions Clone() => (OneNoteVisualPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OneNoteVisualPdfExportOptions {
            PdfOptions = _pdfOptions.Clone(),
            PageRendering = _pageRendering.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("OneNote PDF");
        if (Progress != null) throw new ArgumentException("OneNote to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        if (_pdfOptions.MaxGeneratedOutputBytes != null) {
            throw new ArgumentException("Set MaxOutputBytes on OneNoteVisualPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
        }
        _pageRendering.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested page rendering options take this object's shared settings.</summary>
    internal static OneNoteVisualPdfExportOptions CreateEffective(OneNoteVisualPdfExportOptions? options) {
        OneNoteVisualPdfExportOptions effective = (options ?? new OneNoteVisualPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective._pageRendering);
        effective.Validate();
        return effective;
    }
}
