namespace OfficeIMO.Rtf.Pdf;

/// <summary>
/// Options for importing parser-supported PDF content into the OfficeIMO RTF document model.
/// </summary>
/// <remarks>
/// PDF import is semantic text extraction over the first-party logical PDF reader. It preserves
/// supported document metadata, page breaks, headings, grouped paragraphs, and list markers, but
/// it is not a visual reconstruction of arbitrary fixed-layout PDF content.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfRtfExportOptions {
    /// <summary>Rejects semantic reconstruction when the completed report describes content loss.</summary>
    public bool FailOnLoss { get; set; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }
    /// <summary>
    /// Canonical semantic-read settings used when importing an opened <see cref="OfficeIMO.Pdf.PdfDocument"/>.
    /// Null uses <see cref="OfficeIMO.Pdf.PdfLoadOptions"/>. This setting is ignored when the source is already a
    /// <see cref="OfficeIMO.Pdf.PdfDocumentReadResult"/>.
    /// </summary>
    public OfficeIMO.Pdf.PdfLoadOptions? ReadOptions { get; set; }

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
    public bool ImportImages { get; set; } = true;

    /// <summary>Whether common Heading 1-3 stylesheet entries should be created for imported headings.</summary>
    public bool CreateHeadingStyles { get; set; } = true;

    internal OfficeIMO.Pdf.PdfConversionReport Report { get; } = new OfficeIMO.Pdf.PdfConversionReport();

    /// <summary>Creates a reusable copy of this option set.</summary>
    public PdfRtfExportOptions Clone() => new PdfRtfExportOptions {
        FailOnLoss = FailOnLoss,
        ReadOptions = ReadOptions,
        IncludeMetadata = IncludeMetadata,
        PreservePageBreaks = PreservePageBreaks,
        IncludeEmptyPages = IncludeEmptyPages,
        ImportHeadings = ImportHeadings,
        ImportLists = ImportLists,
        CreateHeadingStyles = CreateHeadingStyles,
        ImportImages = ImportImages
    };

    internal PdfRtfExportOptions CloneForConversion() => Clone();
}
