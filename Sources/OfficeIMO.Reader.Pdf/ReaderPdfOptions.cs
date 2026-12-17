using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

/// <summary>
/// Options for PDF ingestion through the OfficeIMO.Reader adapter.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderPdfOptions {
    private PdfLoadOptions _loadOptions = new PdfLoadOptions();

    /// <summary>
    /// Settings for opening and reading the PDF: password, parser, security and stream budgets, page selection and semantic
    /// read switches. Registration and each read snapshot these settings. ReaderOptions.MaxInputBytes further restricts the
    /// input limit, and a non-null ReaderOptions.OpenPassword replaces <see cref="PdfLoadOptions.Password"/>. The password is
    /// used locally and is not included in extracted content or metadata. When the adapter receives an already reconstructed
    /// PDF result, only the page selection is applied. File inspection and preflight use these settings only when they were
    /// assigned; otherwise they keep their own limits, which are strict for untrusted input.
    /// </summary>
    public PdfLoadOptions LoadOptions {
        get => _loadOptions;
        set {
            _loadOptions = value ?? throw new ArgumentNullException(nameof(value));
            LoadOptionsAssigned = true;
        }
    }

    // Hosts that inspect untrusted files use strict load limits unless the caller chose load options.
    internal bool LoadOptionsAssigned { get; private set; }

    /// <summary>
    /// Creates the default PDF reader profile with page-level chunks and wrapper-friendly Markdown.
    /// </summary>
    public static ReaderPdfOptions CreateOfficeIMOProfile() => new ReaderPdfOptions {
        MarkdownOptions = new PdfLogicalMarkdownOptions {
            IncludePageSeparators = false,
            IncludeImagePlaceholders = true,
            ImageExportMode = PdfLogicalMarkdownImageExportMode.None,
            IncludeLinkAnnotations = true,
            IncludeFormWidgets = true,
            IncludeMarkupAnnotations = true
        }
    };

    /// <summary>
    /// Creates a PDF profile for ingestion that reports incomplete pages and flags substantial raster content for OCR review.
    /// </summary>
    public static ReaderPdfOptions CreateIngestionProfile() {
        ReaderPdfOptions options = CreateOfficeIMOProfile();
        options.AllowPartialPageResults = true;
        options.IncludeMixedPageOcrCandidates = true;
        return options;
    }

    /// <summary>
    /// Markdown rendering options used for page chunk content.
    /// </summary>
    public PdfLogicalMarkdownOptions? MarkdownOptions { get; set; }

    /// <summary>
    /// When true, projects conservative cross-page paragraph continuation evidence into document metadata.
    /// Page-local text and chunks remain unchanged. Default: true.
    /// </summary>
    public bool IncludeParagraphContinuationMetadata { get; set; } = true;

    /// <summary>Optional confidence and soft-hyphen policy for paragraph continuation metadata.</summary>
    public PdfLogicalParagraphContinuationOptions? ParagraphContinuationOptions { get; set; }

    /// <summary>
    /// When true, emits one or more chunks per logical source page. Default: true.
    /// </summary>
    public bool ChunkByPage { get; set; } = true;

    /// <summary>
    /// Keeps readable content when a selected page has a supported page-local decoding failure.
    /// The result includes an outcome for each selected occurrence. Default: false.
    /// </summary>
    public bool AllowPartialPageResults { get; set; }

    /// <summary>
    /// Includes substantial image content on pages that also contain native text in OCR candidate discovery.
    /// Default: false. A candidate is a review signal, not proof that an image contains text.
    /// </summary>
    public bool IncludeMixedPageOcrCandidates { get; set; }

    /// <summary>
    /// Minimum combined visible image area as a fraction of page area for mixed-page OCR candidates.
    /// Defaults to 0.25. Zero considers any visible raster content; values must be finite and between zero and one.
    /// </summary>
    public double MinMixedPageImageAreaRatio { get; set; } = 0.25D;

    /// <summary>
    /// Reads embedded files and portfolio items through the active Reader's handlers as nested documents, sharing the
    /// operation's nested input, depth and document budgets. Their chunks follow the page chunks and each rich result is
    /// kept in <see cref="OfficeDocumentReadResult.NestedDocuments"/>. Only reads through an <see cref="OfficeDocumentReader"/>
    /// with a handler for the attachment can extract it. Default: true.
    /// </summary>
    public bool IncludeAttachmentContent { get; set; } = true;

    /// <summary>
    /// Creates an independent copy for handler registration reuse. Never validates.
    /// </summary>
    public ReaderPdfOptions Clone() {
        return new ReaderPdfOptions {
            _loadOptions = _loadOptions.Clone(),
            LoadOptionsAssigned = LoadOptionsAssigned,
            MarkdownOptions = CloneMarkdownOptions(MarkdownOptions),
            IncludeParagraphContinuationMetadata = IncludeParagraphContinuationMetadata,
            ParagraphContinuationOptions = CloneParagraphContinuationOptions(ParagraphContinuationOptions),
            ChunkByPage = ChunkByPage,
            AllowPartialPageResults = AllowPartialPageResults,
            IncludeMixedPageOcrCandidates = IncludeMixedPageOcrCandidates,
            MinMixedPageImageAreaRatio = MinMixedPageImageAreaRatio,
            IncludeAttachmentContent = IncludeAttachmentContent
        };
    }

    /// <summary>The copy a registration or read works on, after checking every setting.</summary>
    internal ReaderPdfOptions Snapshot() {
        if (double.IsNaN(MinMixedPageImageAreaRatio) || double.IsInfinity(MinMixedPageImageAreaRatio)
            || MinMixedPageImageAreaRatio < 0 || MinMixedPageImageAreaRatio > 1)
            throw new ArgumentOutOfRangeException(nameof(MinMixedPageImageAreaRatio));
        return Clone();
    }

    internal static PdfLogicalParagraphContinuationOptions? CloneParagraphContinuationOptions(PdfLogicalParagraphContinuationOptions? options) {
        if (options is null) return null;

        return new PdfLogicalParagraphContinuationOptions {
            MergePageContinuations = options.MergePageContinuations,
            RejoinSoftHyphens = options.RejoinSoftHyphens,
            MaxSegmentsPerParagraph = options.MaxSegmentsPerParagraph,
            GeometryTolerance = options.GeometryTolerance,
            MinConfidence = options.MinConfidence
        };
    }

    internal static PdfLogicalMarkdownOptions? CloneMarkdownOptions(PdfLogicalMarkdownOptions? options) {
        if (options is null) return null;

        return new PdfLogicalMarkdownOptions {
            IncludePageSeparators = options.IncludePageSeparators,
            IncludeImagePlaceholders = options.IncludeImagePlaceholders,
            ImageExportMode = options.ImageExportMode,
            ImageDirectory = options.ImageDirectory,
            MaxEmbeddedImageBytes = options.MaxEmbeddedImageBytes,
            IncludeLinkAnnotations = options.IncludeLinkAnnotations,
            IncludeInlineEmphasis = options.IncludeInlineEmphasis,
            LinkStyle = options.LinkStyle,
            IncludeFormWidgets = options.IncludeFormWidgets,
            IncludeMarkupAnnotations = options.IncludeMarkupAnnotations,
            AlignNumericTableColumns = options.AlignNumericTableColumns,
            PageSeparator = options.PageSeparator
        };
    }
}
