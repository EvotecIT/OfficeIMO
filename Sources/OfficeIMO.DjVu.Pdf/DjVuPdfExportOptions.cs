using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;

namespace OfficeIMO.DjVu.Pdf;

/// <summary>Bounded scanned-page PDF conversion, retaining stored text and optionally recognizing missing text.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written PDF and <see cref="PdfCreateOptions.MaxGeneratedPages"/>
/// on <see cref="PdfOptions"/> limits the selected pages. The conversion formats no culture-dependent values and reports no
/// progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class DjVuPdfExportOptions : OfficeOutputOptions {
    /// <summary>Default for <see cref="MaxImageBytesPerPage"/>: 32 MiB.</summary>
    public static long DefaultMaxImageBytesPerPage => 32L * 1024 * 1024;
    /// <summary>Default for <see cref="MaxTotalImageBytes"/>: 128 MiB.</summary>
    public static long DefaultMaxTotalImageBytes => 128L * 1024 * 1024;
    /// <summary>Default for <see cref="MaxTextSpans"/>: 200,000.</summary>
    public static int DefaultMaxTextSpans => 200_000;
    /// <summary>Default for <see cref="MaxTextCharacters"/>: 8 Mi characters.</summary>
    public static long DefaultMaxTextCharacters => 8L * 1024 * 1024;

    private const long ImageBytesPerPageCeiling = 128L * 1024 * 1024;

    private DjVuRenderOptions _renderOptions = new DjVuRenderOptions();
    private PdfCreateOptions _pdfOptions = new PdfCreateOptions();
    private OfficeDocumentOcrExecutionOptions _ocrOptions = new OfficeDocumentOcrExecutionOptions();

    /// <summary>One-based source pages in output order. Null selects all pages; duplicates are rejected.</summary>
    public IReadOnlyList<int>? PageNumbers { get; set; }
    /// <summary>Whether stored or explicitly recognized text is embedded as a searchable layer.</summary>
    public bool IncludeText { get; set; } = true;
    /// <summary>Complete-page raster settings. Native source resolution is the default.</summary>
    public DjVuRenderOptions RenderOptions {
        get => _renderOptions;
        set => _renderOptions = value ?? throw new ArgumentNullException(nameof(value));
    }
    /// <summary>PDF writer settings. Page styling is neutral unless <see cref="PdfCreateOptions.Theme"/> is set.</summary>
    public PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }
    /// <summary>Explicit caller-owned engine for absent or empty stored text. Requires an asynchronous conversion entrypoint.</summary>
    public IOcrEngine? OcrEngine { get; set; }
    /// <summary>Existing OCR execution, timeout, and result limits. Present and corrupt stored text are never selected for OCR.</summary>
    public OfficeDocumentOcrExecutionOptions OcrOptions {
        get => _ocrOptions;
        set => _ocrOptions = value ?? throw new ArgumentNullException(nameof(value));
    }
    /// <summary>Maximum encoded PNG bytes retained for one page, at most 128 MiB. Defaults to <see cref="DefaultMaxImageBytesPerPage"/>.</summary>
    public long MaxImageBytesPerPage { get; set; } = DefaultMaxImageBytesPerPage;
    /// <summary>Maximum aggregate encoded PNG bytes retained for the PDF model. Defaults to <see cref="DefaultMaxTotalImageBytes"/>.</summary>
    public long MaxTotalImageBytes { get; set; } = DefaultMaxTotalImageBytes;
    /// <summary>Maximum searchable spans across selected pages. Defaults to <see cref="DefaultMaxTextSpans"/>.</summary>
    public int MaxTextSpans { get; set; } = DefaultMaxTextSpans;
    /// <summary>Maximum searchable UTF-16 text characters across selected pages. Defaults to <see cref="DefaultMaxTextCharacters"/>.</summary>
    public long MaxTextCharacters { get; set; } = DefaultMaxTextCharacters;

    /// <summary>Creates an independent copy of these settings. The caller-owned OCR engine keeps its identity.</summary>
    public DjVuPdfExportOptions Clone() => (DjVuPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new DjVuPdfExportOptions {
            PageNumbers = PageNumbers == null ? null : Array.AsReadOnly(PageNumbers.ToArray()),
            IncludeText = IncludeText,
            RenderOptions = RenderOptions.Clone(),
            PdfOptions = PdfOptions.Clone(),
            OcrEngine = OcrEngine,
            OcrOptions = OcrOptions.Clone(),
            MaxImageBytesPerPage = MaxImageBytesPerPage,
            MaxTotalImageBytes = MaxTotalImageBytes,
            MaxTextSpans = MaxTextSpans,
            MaxTextCharacters = MaxTextCharacters
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("DjVu to PDF");
        if (Progress != null) throw new ArgumentException("DjVu to PDF conversion reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("FileConflict = Rename is not supported; PDF saves write only to the path they are given.", nameof(FileConflict));
        if (PdfOptions.MaxGeneratedOutputBytes != null)
            throw new ArgumentException("Set MaxOutputBytes on DjVuPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
        _ = RenderOptions.Snapshot();
        if (RenderOptions.Region.HasValue || RenderOptions.Rotation != DjVuImageRotation.Declared)
            throw new ArgumentException("PDF conversion requires complete, display-oriented page images.", nameof(RenderOptions));
        if (MaxImageBytesPerPage <= 0 || MaxImageBytesPerPage > ImageBytesPerPageCeiling) throw new ArgumentOutOfRangeException(nameof(MaxImageBytesPerPage));
        if (MaxTotalImageBytes <= 0) throw new ArgumentOutOfRangeException(nameof(MaxTotalImageBytes));
        if (MaxTextSpans <= 0) throw new ArgumentOutOfRangeException(nameof(MaxTextSpans));
        if (MaxTextCharacters <= 0) throw new ArgumentOutOfRangeException(nameof(MaxTextCharacters));
        if (OcrEngine != null && !IncludeText) throw new ArgumentException("OCR requires IncludeText.", nameof(OcrEngine));
    }

    internal static DjVuPdfExportOptions CreateEffective(DjVuPdfExportOptions? options) {
        DjVuPdfExportOptions effective = (options ?? new DjVuPdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }

    internal PdfCreateOptions CreatePdfSnapshot() {
        PdfCreateOptions snapshot = PdfCreateOptions.CreateConversionSnapshot(PdfOptions);
        snapshot.MaxGeneratedOutputBytes = MaxOutputBytes;
        return snapshot;
    }
}
