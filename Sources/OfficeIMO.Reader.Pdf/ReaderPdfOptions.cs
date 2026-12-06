using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

/// <summary>
/// Options for PDF ingestion through the OfficeIMO.Reader adapter.
/// </summary>
public sealed class ReaderPdfOptions {
    /// <summary>Optional password used locally to open an encrypted PDF. It is not included in extracted content or metadata.</summary>
    public string? Password { get; set; }

    /// <summary>Full canonical parser, security and stream budgets. Registration and each read snapshot these settings.
    /// ReaderOptions.MaxInputBytes further restricts the input limit; Password overrides this password when non-null.</summary>
    public PdfLoadOptions? LoadOptions { get; set; }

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
    /// Canonical semantic read settings. Null uses <see cref="PdfLoadOptions"/>.
    /// When the adapter receives an already reconstructed PDF result, only its page selection is applied.
    /// </summary>
    public PdfLoadOptions? ReadOptions { get; set; }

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
    public double MinimumMixedPageImageAreaRatio { get; set; } = 0.25D;

    /// <summary>
    /// Reads embedded files and portfolio items through the active Reader's handlers as nested documents, sharing the
    /// operation's nested input, depth and document budgets. Their chunks follow the page chunks and each rich result is
    /// kept in <see cref="OfficeDocumentReadResult.NestedDocuments"/>. Only reads through an <see cref="OfficeDocumentReader"/>
    /// with a handler for the attachment can extract it. Default: true.
    /// </summary>
    public bool IncludeAttachmentContent { get; set; } = true;

    /// <summary>
    /// Creates a defensive copy for handler registration reuse.
    /// </summary>
    public ReaderPdfOptions Clone() {
        if (double.IsNaN(MinimumMixedPageImageAreaRatio) || double.IsInfinity(MinimumMixedPageImageAreaRatio)
            || MinimumMixedPageImageAreaRatio < 0 || MinimumMixedPageImageAreaRatio > 1)
            throw new ArgumentOutOfRangeException(nameof(MinimumMixedPageImageAreaRatio));
        return new ReaderPdfOptions {
            Password = Password,
            LoadOptions = LoadOptions?.Clone(),
            ReadOptions = ReadOptions?.Clone(),
            MarkdownOptions = CloneMarkdownOptions(MarkdownOptions),
            IncludeParagraphContinuationMetadata = IncludeParagraphContinuationMetadata,
            ParagraphContinuationOptions = CloneParagraphContinuationOptions(ParagraphContinuationOptions),
            ChunkByPage = ChunkByPage,
            AllowPartialPageResults = AllowPartialPageResults,
            IncludeMixedPageOcrCandidates = IncludeMixedPageOcrCandidates,
            MinimumMixedPageImageAreaRatio = MinimumMixedPageImageAreaRatio,
            IncludeAttachmentContent = IncludeAttachmentContent
        };
    }

    internal static PdfLogicalParagraphContinuationOptions? CloneParagraphContinuationOptions(PdfLogicalParagraphContinuationOptions? options) {
        if (options is null) return null;

        return new PdfLogicalParagraphContinuationOptions {
            MergePageContinuations = options.MergePageContinuations,
            RejoinSoftHyphens = options.RejoinSoftHyphens,
            MaximumSegmentsPerParagraph = options.MaximumSegmentsPerParagraph,
            GeometryTolerance = options.GeometryTolerance,
            MinimumConfidence = options.MinimumConfidence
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
