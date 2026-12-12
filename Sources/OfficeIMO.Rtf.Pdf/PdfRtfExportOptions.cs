namespace OfficeIMO.Rtf.Pdf;

/// <summary>
/// Options for importing parser-supported PDF content into the OfficeIMO RTF document model.
/// </summary>
/// <remarks>
/// PDF import is semantic text extraction over the first-party logical PDF reader. It preserves
/// supported document metadata, page breaks, headings, grouped paragraphs, and list markers, but
/// it is not a visual reconstruction of arbitrary fixed-layout PDF content. An opened
/// <see cref="OfficeIMO.Pdf.PdfDocument"/> is read with the settings it was loaded with; to read it differently, call
/// <see cref="OfficeIMO.Pdf.PdfDocument.Read(OfficeIMO.Pdf.PdfLoadOptions?, System.Threading.CancellationToken)"/> and
/// convert the read result. <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>.
/// The import reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/>
/// and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfRtfExportOptions : OfficeOutputOptions {
    internal System.Threading.CancellationToken CancellationToken { get; set; }

    /// <summary>Whether PDF Info dictionary metadata should be copied into the RTF info destination.</summary>
    public bool IncludeMetadata { get; set; } = true;

    /// <summary>Whether page transitions should be represented by RTF page-break-before paragraphs.</summary>
    public bool PreservePageBreaks { get; set; } = true;

    /// <summary>Whether empty PDF pages should produce an empty RTF paragraph when page breaks are preserved.</summary>
    public bool IncludeEmptyPages { get; set; }

    /// <summary>Whether logical heading lines should be imported as RTF heading-like paragraphs.</summary>
    public bool ImportHeadings { get; set; } = true;

    /// <summary>Whether logical list items should be imported as RTF list paragraphs with fallback marker text.</summary>
    public bool ImportLists { get; set; } = true;

    /// <summary>Whether visible PDF images should be embedded as RTF pictures. Clipped images carry only their visible pixels.</summary>
    public bool IncludeImages { get; set; } = true;

    /// <summary>Whether common Heading 1-3 stylesheet entries should be created for imported headings.</summary>
    public bool CreateHeadingStyles { get; set; } = true;

    internal OfficeIMO.Pdf.PdfConversionReport Report { get; } = new OfficeIMO.Pdf.PdfConversionReport();

    /// <summary>Creates an independent copy of these settings.</summary>
    public PdfRtfExportOptions Clone() => (PdfRtfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PdfRtfExportOptions {
            IncludeMetadata = IncludeMetadata,
            PreservePageBreaks = PreservePageBreaks,
            IncludeEmptyPages = IncludeEmptyPages,
            ImportHeadings = ImportHeadings,
            ImportLists = ImportLists,
            CreateHeadingStyles = CreateHeadingStyles,
            IncludeImages = IncludeImages
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PDF to RTF");
        if (Progress != null) throw new ArgumentException("PDF to RTF reports no progress, so Progress must stay null.", nameof(Progress));
    }

    internal static PdfRtfExportOptions CreateEffective(PdfRtfExportOptions? options) {
        PdfRtfExportOptions effective = (options ?? new PdfRtfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }
}
