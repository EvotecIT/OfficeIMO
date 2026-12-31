using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>Controls canonical parsing, OCR rendering, confidence filtering, and native-text overlap removal.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfOcrMergeOptions {
    // Form review hosts retain their operation/admission ownership through actual provider cleanup.
    internal bool AwaitProviderSettlement { get; set; }
    /// <summary>
    /// Canonical semantic-read settings, including page selection, layout, stage customization,
    /// and understanding budgets. OCR evidence is processed by this same read pipeline.
    /// </summary>
    public PdfLoadOptions ReadOptions { get; set; } = PdfLoadOptions.Default;
    /// <summary>
    /// Rebuilds OCR lines, columns, tables, and reading order from accepted word geometry using the
    /// canonical understanding stages. False preserves provider line hierarchy and order.
    /// Use true when a provider joins separate columns into one line. Original word geometry is retained.
    /// </summary>
    public bool ReconstructLayout { get; set; }
    /// <summary>Requested language tag or provider-specific expression forwarded to the OCR engine.</summary>
    public string? Language { get; set; }
    /// <summary>Optional source path or logical name attached to OCR requests.</summary>
    public string? SourceName { get; set; }
    /// <summary>Optional stable source identifier attached to OCR requests.</summary>
    public string? SourceId { get; set; }
    /// <summary>Uses line spans when the engine does not return word spans.</summary>
    public bool UseLineSpansWhenWordsUnavailable { get; set; } = true;
    /// <summary>Confidence used when neither a span nor the overall result reports one. Defaults to zero.</summary>
    public double ConfidenceWhenUnavailable { get; set; }
    /// <summary>Provider-specific scalar options forwarded to the OCR engine.</summary>
    public IReadOnlyDictionary<string, string> ProviderOptions { get; set; } =
        new Dictionary<string, string>(StringComparer.Ordinal);
    private double? _dpi;
    /// <summary>
    /// DPI for rendering the pages. Until it is set, the DPI follows the scan that fills a page: at least 150, and at most
    /// what gives the page as many pixels as an A4 page at 300 DPI. A value set here is used as it is, also when it is 150.
    /// </summary>
    public double Dpi { get => _dpi ?? DefaultDpi; set => _dpi = value; }
    internal const double DefaultDpi = 150D;
    internal bool UsesScanResolution => _dpi is null;
    /// <summary>Optional shared raster decoder for source encodings such as JPEG 2000.</summary>
    public OfficeIMO.Drawing.IOfficeRasterImageCodec? ImageCodec { get; set; }
    /// <summary>
    /// Straightens pages for the provider that lean by about 1 to 15 degrees, lie on their side or are upside down. Defaults to true.
    /// A page is changed only when its lines of text show the angle clearly, and it is turned only by a provider that detects
    /// orientation, which can take one or two extra calls for that page. The PDF and all positions stay those of the original page.
    /// Has no effect when <see cref="ScanProcessing"/> or <see cref="Perspective"/> is set, because they decide the geometry.
    /// </summary>
    public bool StraightenScans { get; set; } = true;
    /// <summary>Optional shared scan-cleanup settings. Null preserves the tones of the rendered page.</summary>
    public OfficeIMO.Drawing.OfficeScanProcessingOptions? ScanProcessing { get; set; }
    /// <summary>Optional explicit perspective corners, relative to each selected region or full page. Applied before affine cleanup.</summary>
    public OfficeIMO.Drawing.OfficeScanPerspectiveOptions? Perspective { get; set; }
    /// <summary>Optional OCR rectangles, at most one per page. A nonempty list sends only these pages and cropped pixels to the provider.
    /// Every region page must also belong to ReadOptions.PageSelector when it is supplied.</summary>
    public IReadOnlyList<PdfOcrPageRegion> Regions { get; set; } = Array.Empty<PdfOcrPageRegion>();
    /// <summary>Requests provider orientation evidence for every page before recognition, not only for pages that seem to be turned. Unsupported or inconclusive detection retains the source orientation.</summary>
    public bool DetectOrientation { get; set; }
    /// <summary>
    /// Minimum normalized provider orientation confidence required to rotate the OCR image. The default suits Tesseract, which
    /// reports far less than its full score for most pages that it turns correctly. Raise it when a wrongly turned page costs more than a missed one.
    /// </summary>
    public double MinOrientationConfidence { get; set; } = 0.2D;
    /// <summary>Minimum accepted provider confidence from 0 through 1.</summary>
    public double MinConfidence { get; set; } = 0.5D;
    /// <summary>Overlap ratio at which OCR words duplicating native text are removed.</summary>
    public double NativeTextOverlapThreshold { get; set; } = 0.5D;
    /// <summary>Maximum pages sent to the provider, checked before the first one. Defaults to 10,000. Lower it to cap the bill of a paid service.</summary>
    public int MaxPages { get; set; } = 10_000;
    /// <summary>Maximum total duration for one provider call, including exclusive-engine wait time. Defaults to two minutes.</summary>
    public TimeSpan ProviderTimeout { get; set; } = TimeSpan.FromMinutes(2);
    /// <summary>Maximum pixels rendered per page.</summary>
    public long MaxPixelsPerPage { get; set; } = 100_000_000L;
    /// <summary>Maximum page requests in flight. Providers without concurrent-request support always run one at a time.</summary>
    public int MaxConcurrentPages { get; set; } = 1;
    /// <summary>Maximum encoded PNG bytes for one OCR request.</summary>
    public long MaxRenderedBytesPerPage { get; set; } = 64L * 1024L * 1024L;
    /// <summary>Maximum detailed spans inspected from the provider for one page.</summary>
    public int MaxOcrSpansPerPage { get; set; } = 100_000;
    /// <summary>Maximum OCR words accepted from the provider for one page.</summary>
    public int MaxOcrWordsPerPage { get; set; } = 50_000;
    /// <summary>Maximum aggregate selected OCR span characters inspected for one page.</summary>
    public int MaxOcrTextCharactersPerPage { get; set; } = 4 * 1024 * 1024;
    /// <summary>Maximum aggregate raw block, paragraph, and line identifier characters inspected for one page.</summary>
    public int MaxOcrHierarchyCharactersPerPage { get; set; } = 4 * 1024 * 1024;
    /// <summary>Maximum provider diagnostics accepted for one page.</summary>
    public int MaxDiagnosticsPerPage { get; set; } = 1_000;
    /// <summary>Maximum aggregate provider diagnostic characters accepted for one page.</summary>
    public int MaxDiagnosticCharactersPerPage { get; set; } = 1 * 1024 * 1024;
    /// <summary>Maximum aggregate provider, model, and language metadata characters accepted for one page.</summary>
    public int MaxProviderMetadataCharactersPerPage { get; set; } = 16 * 1024;
    /// <summary>Maximum logical native text blocks and raw native spans considered for OCR overlap on one page.</summary>
    public int MaxNativeTextBlocksPerPage { get; set; } = 100_000;
    /// <summary>Maximum aggregate native span characters inspected for OCR overlap on one page, including concealed spans.</summary>
    public int MaxNativeTextCharactersPerPage { get; set; } = 8 * 1024 * 1024;
    /// <summary>Maximum native-text overlap comparisons performed for one page.</summary>
    public long MaxNativeTextOverlapComparisonsPerPage { get; set; } = 5_000_000L;
    /// <summary>Maximum overlapping native-text fragments retained while testing one OCR word.</summary>
    public int MaxNativeTextOverlapIntersectionsPerWord { get; set; } = 10_000;
    /// <summary>Maximum characters retained in one merged native/OCR text result.</summary>
    public int MaxMergedTextCharactersPerPage { get; set; } = 8 * 1024 * 1024;
    /// <summary>Copies these options without checking them. <see cref="Validate"/> checks them, and recognition calls it when it starts.</summary>
    public PdfOcrMergeOptions Clone() {
        return new PdfOcrMergeOptions {
            AwaitProviderSettlement = AwaitProviderSettlement,
            ReadOptions = ReadOptions?.Clone()!,
            ReconstructLayout = ReconstructLayout,
            Language = Language,
            SourceName = SourceName,
            SourceId = SourceId,
            UseLineSpansWhenWordsUnavailable = UseLineSpansWhenWordsUnavailable,
            ConfidenceWhenUnavailable = ConfidenceWhenUnavailable,
            ProviderOptions = ProviderOptions == null
                ? new Dictionary<string, string>(StringComparer.Ordinal)
                : ProviderOptions.ToDictionary(static pair => pair.Key, static pair => pair.Value, StringComparer.Ordinal),
            _dpi = _dpi,
            ImageCodec = ImageCodec,
            StraightenScans = StraightenScans,
            ScanProcessing = ScanProcessing?.Clone(),
            Perspective = Perspective?.Clone(),
            Regions = Regions?.ToArray()!,
            DetectOrientation = DetectOrientation,
            MinOrientationConfidence = MinOrientationConfidence,
            MinConfidence = MinConfidence,
            NativeTextOverlapThreshold = NativeTextOverlapThreshold,
            MaxPages = MaxPages,
            ProviderTimeout = ProviderTimeout,
            MaxPixelsPerPage = MaxPixelsPerPage,
            MaxConcurrentPages = MaxConcurrentPages,
            MaxRenderedBytesPerPage = MaxRenderedBytesPerPage,
            MaxOcrSpansPerPage = MaxOcrSpansPerPage,
            MaxOcrWordsPerPage = MaxOcrWordsPerPage,
            MaxOcrTextCharactersPerPage = MaxOcrTextCharactersPerPage,
            MaxOcrHierarchyCharactersPerPage = MaxOcrHierarchyCharactersPerPage,
            MaxDiagnosticsPerPage = MaxDiagnosticsPerPage,
            MaxDiagnosticCharactersPerPage = MaxDiagnosticCharactersPerPage,
            MaxProviderMetadataCharactersPerPage = MaxProviderMetadataCharactersPerPage,
            MaxNativeTextBlocksPerPage = MaxNativeTextBlocksPerPage,
            MaxNativeTextCharactersPerPage = MaxNativeTextCharactersPerPage,
            MaxNativeTextOverlapComparisonsPerPage = MaxNativeTextOverlapComparisonsPerPage,
            MaxNativeTextOverlapIntersectionsPerWord = MaxNativeTextOverlapIntersectionsPerWord,
            MaxMergedTextCharactersPerPage = MaxMergedTextCharactersPerPage
        };
    }

    /// <summary>Resolves the page selection and optional region restriction against an actual document page count.</summary>
    /// <remarks>Preserves requested page order. Invalid region pages and the configured page budget are rejected before rendering.</remarks>
    public IReadOnlyList<int> GetSelectedPages(int pageCount) {
        Validate();
        ArgumentOutOfRangeException.ThrowIfNegative(pageCount);
        int[] pages = ReadOptions.PageSelector?.Resolve(pageCount).ToArray()
            ?? Enumerable.Range(1, pageCount).ToArray();
        if (Regions.Count > 0) {
            var regionPages = new HashSet<int>(Regions.Select(region => region.PageNumber));
            if (regionPages.Any(page => !pages.Contains(page)))
                throw new ArgumentException("Each OCR region must refer to an existing selected page.", nameof(Regions));
            pages = pages.Where(regionPages.Contains).ToArray();
        }
        if (pages.Length > MaxPages) throw PdfReadLimit.ExceededOption(nameof(PdfOcrMergeOptions), nameof(MaxPages), MaxPages, pages.Length);
        return pages;
    }

    /// <summary>Checks every setting and throws for the first one that recognition cannot use.</summary>
    public void Validate() {
        ScanProcessing?.Validate();
        Perspective?.Validate();
        ArgumentNullException.ThrowIfNull(Regions);
        if (Regions.Count > MaxPages || Regions.Any(region => region == null) || Regions.Select(region => region.PageNumber).Distinct().Count() != Regions.Count)
            throw new ArgumentException("OCR regions require unique pages within MaxPages.", nameof(Regions));
        Guard.NotNull(ReadOptions, nameof(ReadOptions));
        PdfLoadOptions.Resolve(ReadOptions);
        Guard.Positive(Dpi, nameof(Dpi));
        ValidateRatio(MinConfidence, nameof(MinConfidence));
        ValidateRatio(MinOrientationConfidence, nameof(MinOrientationConfidence));
        ValidateRatio(ConfidenceWhenUnavailable, nameof(ConfidenceWhenUnavailable));
        ValidateRatio(NativeTextOverlapThreshold, nameof(NativeTextOverlapThreshold));
        Guard.PositiveInteger(MaxPages, nameof(MaxPages));
        if (ProviderTimeout <= TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(ProviderTimeout));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPixelsPerPage);
        Guard.PositiveInteger(MaxConcurrentPages, nameof(MaxConcurrentPages));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRenderedBytesPerPage);
        Guard.PositiveInteger(MaxOcrSpansPerPage, nameof(MaxOcrSpansPerPage));
        Guard.PositiveInteger(MaxOcrWordsPerPage, nameof(MaxOcrWordsPerPage));
        Guard.PositiveInteger(MaxOcrTextCharactersPerPage, nameof(MaxOcrTextCharactersPerPage));
        Guard.PositiveInteger(MaxOcrHierarchyCharactersPerPage, nameof(MaxOcrHierarchyCharactersPerPage));
        Guard.PositiveInteger(MaxDiagnosticsPerPage, nameof(MaxDiagnosticsPerPage));
        Guard.PositiveInteger(MaxDiagnosticCharactersPerPage, nameof(MaxDiagnosticCharactersPerPage));
        Guard.PositiveInteger(MaxProviderMetadataCharactersPerPage, nameof(MaxProviderMetadataCharactersPerPage));
        Guard.PositiveInteger(MaxNativeTextBlocksPerPage, nameof(MaxNativeTextBlocksPerPage));
        Guard.PositiveInteger(MaxNativeTextCharactersPerPage, nameof(MaxNativeTextCharactersPerPage));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxNativeTextOverlapComparisonsPerPage);
        Guard.PositiveInteger(MaxNativeTextOverlapIntersectionsPerWord, nameof(MaxNativeTextOverlapIntersectionsPerWord));
        Guard.PositiveInteger(MaxMergedTextCharactersPerPage, nameof(MaxMergedTextCharactersPerPage));
    }

    private static void ValidateRatio(double value, string name) {
        if (value < 0D || value > 1D || double.IsNaN(value)) throw new ArgumentOutOfRangeException(name);
    }
}
