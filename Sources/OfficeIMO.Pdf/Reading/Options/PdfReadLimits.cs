namespace OfficeIMO.Pdf;

/// <summary>Resource budgets applied while parsing PDF syntax and object graphs.</summary>
public sealed partial class PdfReadLimits {
    internal const int DefaultMaxDecodedStreamBytes = 256 * 1024 * 1024;
    internal const long DefaultMaxTotalDecodedStreamBytes = 512L * 1024L * 1024L;
    internal const int DefaultMaxContentOperations = 16_000_000;
    internal const int OperationsPerFormDraw = 16;
    internal const int DefaultMaxContentOperands = 16_000_000;
    internal const int DefaultMaxObjectCharacters = 16_000_000;
    internal const int DefaultMaxTokensPerObject = 1_000_000;
    internal const int DefaultMaxContentNestingDepth = 128;
    internal const int DefaultMaxGraphicsStateDepth = 1_024;
    internal const int DefaultMaxPageContentBytes = 256 * 1024 * 1024;
    internal const long DefaultMaxRetainedContentBytes = 512L * 1024L * 1024L;
    internal const int DefaultMaxActualTextCharacters = 1_000_000;
    internal const int DefaultMaxDecodedTextCharacters = 10_000_000;
    internal const int DefaultMaxTextSearchMatches = 1_000_000;
    internal const int DefaultMaxTextSearchFlowComparisons = 1_000_000;
    internal const int DefaultMaxTextSearchTableDetectionWork = 1_000_000;
    internal const int DefaultMaxNameTreeNodes = 100_000;
    internal const int DefaultMaxNameTreeDepth = 128;
    internal const int DefaultMaxJavaScriptBytes = 4_000_000;
    internal const int DefaultMaxJavaScripts = 10_000;
    internal const int DefaultMaxWidgetActions = 100_000;
    internal const long DefaultMaxTotalJavaScriptBytes = 32L * 1024L * 1024L;
    internal const int DefaultMaxAttachments = 100_000;
    internal const long DefaultMaxTotalAttachmentBytes = 256L * 1024L * 1024L;
    internal const int DefaultMaxPositionedTextCharactersPerPage = 1_000_000;
    internal const int DefaultMaxPositionedTextWorkCharactersPerPage = 1_000_000;
    internal const int DefaultMaxPositionedTextProjectionCharactersPerPage = 10_000_000;
    internal const int DefaultMaxClippedTextFontCopyWorkPerPage = 1_000_000;
    internal const long DefaultMaxClippingIntersectionWorkPerPage = 5_000_000L;
    internal const int DefaultMaxPrintProductionContexts = 4_096;
    internal const int DefaultMaxPrintProductionOperations = 5_000_000;
    internal const int DefaultMaxType3GlyphInvocationsPerPage = 1_000_000;
    internal const int DefaultMaxImageReferenceSteps = 100_000;

    /// <summary>Maximum input byte count accepted before text/object scanning. Set through <see cref="PdfLoadOptions.MaxInputBytes"/>.</summary>
    internal long MaxInputBytes { get; set; } = 512L * 1024L * 1024L;

    /// <summary>
    /// Maximum number of indirect objects accepted. Default: 500,000, or one for every 32 bytes of the file and its decoded
    /// object streams when that is more, so a long tagged document opens. A value set here stays the limit for any file.
    /// </summary>
    public int MaxIndirectObjects {
        get => _maxIndirectObjects ?? _defaultMaxIndirectObjects;
        set => _maxIndirectObjects = value;
    }

    /// <summary>Maximum raw byte count allocated for one stream. Default: 256 MiB.</summary>
    public int MaxRawStreamBytes { get; set; } = 256 * 1024 * 1024;

    /// <summary>Maximum decoded byte count produced from one filtered stream. Default: 256 MiB.</summary>
    public int MaxDecodedStreamBytes { get; set; } = DefaultMaxDecodedStreamBytes;

    /// <summary>Maximum aggregate decoded stream bytes cached while parsing one document. Default: 512 MiB.</summary>
    public long MaxTotalDecodedStreamBytes { get; set; } = DefaultMaxTotalDecodedStreamBytes;

    /// <summary>
    /// Maximum aggregate decoded content-stream bytes materialized for one page. Default: 256 MiB. A form counts each time
    /// it is drawn. After 4,096 repeated draws from inside other forms, soft masks, patterns or annotation appearances, each
    /// further one counts as at least 4 KiB.
    /// </summary>
    public int MaxPageContentBytes { get; set; } = DefaultMaxPageContentBytes;

    /// <summary>Maximum aggregate decoded content-stream bytes retained by one document-wide validation operation. Default: 512 MiB.</summary>
    public long MaxRetainedContentBytes { get; set; } = DefaultMaxRetainedContentBytes;

    /// <summary>Maximum characters emitted from marked-content ActualText replacements on one page, including nested Form XObjects. Default: 1,000,000.</summary>
    public int MaxActualTextCharacters { get; set; } = DefaultMaxActualTextCharacters;

    /// <summary>Maximum font-decoded text characters emitted on one page, including nested Form XObjects. Default: 10,000,000.</summary>
    public int MaxDecodedTextCharacters { get; set; } = DefaultMaxDecodedTextCharacters;

    /// <summary>Maximum text-search matches materialized by one Find or ReplaceAll operation. Default: 100,000.</summary>
    public int MaxTextSearchMatches { get; set; } = DefaultMaxTextSearchMatches;

    /// <summary>Maximum geometric line-pair comparisons while grouping text-search flows on one page. Default: 1,000,000.</summary>
    public int MaxTextSearchFlowComparisons { get; set; } = DefaultMaxTextSearchFlowComparisons;

    /// <summary>Maximum layout work spent detecting table cells for text search on one page. Default: 1,000,000.</summary>
    public int MaxTextSearchTableDetectionWork { get; set; } = DefaultMaxTextSearchTableDetectionWork;

    /// <summary>Maximum characters tokenized from one object or dictionary. Default: 16,000,000.</summary>
    public int MaxObjectCharacters { get; set; } = DefaultMaxObjectCharacters;

    /// <summary>Maximum syntax tokens accepted in one object or dictionary. Default: 1,000,000.</summary>
    public int MaxTokensPerObject { get; set; } = DefaultMaxTokensPerObject;

    /// <summary>Maximum nested array/dictionary depth accepted by the object parser. Default: 128.</summary>
    public int MaxObjectNestingDepth { get; set; } = 128;

    /// <summary>Maximum wall-clock time spent in the core object parsing pass. Default: 30 seconds.</summary>
    public TimeSpan MaxObjectParsingTime { get; set; } = TimeSpan.FromSeconds(30);

    /// <summary>Maximum cross-reference revisions discovered in one input. Default: 10,000.</summary>
    public int MaxRevisions { get; set; } = 10_000;

    /// <summary>Maximum page-tree branch nodes (<c>/Pages</c> dictionaries) traversed. Pages themselves count toward <see cref="MaxPages"/>. Default: 100,000.</summary>
    public int MaxPageTreeNodes { get; set; } = 100_000;

    /// <summary>Maximum nested page-tree depth. Default: 1,024.</summary>
    public int MaxPageTreeDepth { get; set; } = 1_024;

    /// <summary>Maximum pages discovered in one document. Default: 100,000.</summary>
    public int MaxPages { get; set; } = 100_000;

    /// <summary>Maximum AcroForm field-tree nodes or terminal fields. Default: 100,000.</summary>
    public int MaxFormFields { get; set; } = 100_000;

    /// <summary>Maximum nested AcroForm field-tree depth. Default: 256.</summary>
    public int MaxFormFieldDepth { get; set; } = 256;

    /// <summary>Maximum indirect nodes traversed in one PDF name tree. Default: 100,000.</summary>
    public int MaxNameTreeNodes { get; set; } = DefaultMaxNameTreeNodes;

    /// <summary>Maximum nested PDF name-tree depth. Default: 128.</summary>
    public int MaxNameTreeDepth { get; set; } = DefaultMaxNameTreeDepth;

    /// <summary>Maximum decoded source bytes retained for one named, form-field or widget JavaScript action. Default: 4,000,000.</summary>
    public int MaxJavaScriptBytes { get; set; } = DefaultMaxJavaScriptBytes;

    /// <summary>Maximum JavaScript entries discovered in one PDF action surface. Default: 10,000.</summary>
    public int MaxJavaScripts { get; set; } = DefaultMaxJavaScripts;

    /// <summary>Maximum field and widget action nodes materialized while reading AcroForm action graphs. Default: 100,000.</summary>
    public int MaxWidgetActions { get; set; } = DefaultMaxWidgetActions;

    /// <summary>Maximum aggregate decoded source bytes retained for one PDF JavaScript action surface. Default: 32 MiB.</summary>
    public long MaxTotalJavaScriptBytes { get; set; } = DefaultMaxTotalJavaScriptBytes;

    /// <summary>Maximum attachment records discovered across name trees, associated files, and annotations. Default: 100,000.</summary>
    public int MaxAttachments { get; set; } = DefaultMaxAttachments;

    /// <summary>Maximum aggregate decoded bytes retained for unique embedded attachment streams. Default: 256 MiB.</summary>
    public long MaxTotalAttachmentBytes { get; set; } = DefaultMaxTotalAttachmentBytes;

    /// <summary>Maximum named appearance states declared for one AcroForm widget. Default: 4,096.</summary>
    public int MaxFormFieldAppearanceStates { get; set; } = 4_096;

    /// <summary>Maximum annotations declared on one page. Default: 100,000.</summary>
    public int MaxAnnotationsPerPage { get; set; } = 100_000;

    /// <summary>Maximum named color-space resources inspected on one page. Default: 4,096.</summary>
    public int MaxColorSpaceResourcesPerPage { get; set; } = 4_096;

    /// <summary>
    /// Maximum operators parsed from one page or form content stream. Default: 16,000,000;
    /// <see cref="PdfLoadOptions.UntrustedDefaults"/> uses 1,000,000. Each draw of a form counts as 16 operators, which
    /// allows about 1,000,000 draws by default and 62,500 for untrusted files. Raise it for a map or plan that repeats more symbols.
    /// </summary>
    public int MaxContentOperations { get; set; } = DefaultMaxContentOperations;

    /// <summary>Maximum aggregate pixels sampled from function shadings during one page projection. Default: 16,000,000.</summary>
    public int MaxFunctionShadingPixels { get; set; } = 16_000_000;

    /// <summary>Maximum aggregate calculator work for function shading during one page projection. Default: 512,000,000.</summary>
    public int MaxFunctionShadingEvaluationWork { get; set; } = 512_000_000;

    /// <summary>Maximum operand values and dictionary keys parsed from one page or form content stream,
    /// and maximum cumulative dash-array entries projected during one page operation, including nested forms. Default: 16,000,000.</summary>
    public int MaxContentOperands { get; set; } = DefaultMaxContentOperands;

    /// <summary>Maximum nested lexical arrays/dictionaries, marked-content scopes, or form XObjects while parsing page content. Default: 128.</summary>
    public int MaxContentNestingDepth { get; set; } = DefaultMaxContentNestingDepth;

    /// <summary>Maximum graphics states saved with <c>q</c> and not yet restored with <c>Q</c> in one content stream:
    /// page contents, a form XObject, a pattern, a Type 3 glyph or an annotation appearance. Default: 1,024.</summary>
    /// <remarks>
    /// The count includes the save the reader adds when it positions or clips that content for drawing, and a stream
    /// interpreted while another is still open adds to the open stream's count. ISO 32000 leaves the depth to
    /// implementations, and the PDF 1.7 reference lists 28 for Acrobat. The default leaves wide room above that for
    /// documents that save without restoring, while bounding the state kept for them.
    /// </remarks>
    public int MaxGraphicsStateDepth { get; set; } = DefaultMaxGraphicsStateDepth;

    /// <summary>Maximum Type 3 glyph programs invoked while rendering one page, including nested forms. Default: 1,000,000.</summary>
    public int MaxType3GlyphInvocationsPerPage { get; set; } = DefaultMaxType3GlyphInvocationsPerPage;

    /// <summary>Maximum indirect-reference steps followed while resolving one image's filter and decode-parameter arrays. Default: 100,000.</summary>
    public int MaxImageReferenceSteps { get; set; } = DefaultMaxImageReferenceSteps;

    /// <summary>Maximum characters expanded into individually positioned drawing glyphs per page, including nested forms. Glyph frames rejected by page or clip bounds do not count. Default: 1,000,000; <see cref="PdfLoadOptions.UntrustedDefaults"/> uses 100,000.</summary>
    public int MaxPositionedTextCharactersPerPage { get; set; } = DefaultMaxPositionedTextCharactersPerPage;

    /// <summary>Maximum characters materialized or measured for positioned-glyph visibility in one page render, including invisible glyphs and nested forms. Charged before glyph strings or outlines are allocated. Default: 1,000,000; <see cref="PdfLoadOptions.UntrustedDefaults"/> uses 100,000.</summary>
    public int MaxPositionedTextWorkCharactersPerPage { get; set; } = DefaultMaxPositionedTextWorkCharactersPerPage;

    /// <summary>Maximum characters scanned while projecting spaced text on one rendered page, including clipped and off-page runs. Default: 10,000,000; <see cref="PdfLoadOptions.UntrustedDefaults"/> uses 1,000,000.</summary>
    public int MaxPositionedTextProjectionCharactersPerPage { get; set; } = DefaultMaxPositionedTextProjectionCharactersPerPage;

    /// <summary>Maximum estimated face comparisons while copying fonts for clipped positioned text on one page. Default: 1,000,000.</summary>
    public int MaxClippedTextFontCopyWorkPerPage { get; set; } = DefaultMaxClippedTextFontCopyWorkPerPage;

    /// <summary>
    /// Maximum clip-path intersection work (flattened vertices compared) while resolving the clipping paths of one page
    /// operation. Default: 5,000,000; <see cref="PdfLoadOptions.UntrustedDefaults"/> uses 1,000,000. Rendering retains
    /// clipped geometry per element, so higher values also raise render memory.
    /// </summary>
    public long MaxClippingIntersectionWorkPerPage { get; set; } = DefaultMaxClippingIntersectionWorkPerPage;

    /// <summary>Maximum distinct content-stream contexts examined by one PDF/X color inspection. Default: 4,096.</summary>
    public int MaxPrintProductionContexts { get; set; } = DefaultMaxPrintProductionContexts;

    /// <summary>Maximum aggregate content operations examined by one PDF/X color inspection. Default: 5,000,000.</summary>
    public int MaxPrintProductionOperations { get; set; } = DefaultMaxPrintProductionOperations;

    internal PdfReadLimits WithMinimumInputBytes(long minimumInputBytes) {
        return WithMinimumStructure(minimumInputBytes, MaxIndirectObjects);
    }

    internal PdfReadLimits WithMinimumStructure(long minimumInputBytes, int minimumIndirectObjects) {
        return WithGeneratedOutput(minimumInputBytes, minimumIndirectObjects, default);
    }

    internal PdfReadLimits WithGeneratedOutput(
        long minimumInputBytes,
        int minimumIndirectObjects,
        PdfGeneratedOutputGrowth growth) {
        if (minimumInputBytes <= 0L) throw new ArgumentOutOfRangeException(nameof(minimumInputBytes), "Minimum input bytes must be positive.");
        if (minimumIndirectObjects <= 0) throw new ArgumentOutOfRangeException(nameof(minimumIndirectObjects), "Minimum indirect objects must be positive.");
        return new PdfReadLimits {
            MaxInputBytes = Math.Max(MaxInputBytes, minimumInputBytes),
            _maxIndirectObjects = _maxIndirectObjects is int fixedObjects ? Math.Max(fixedObjects, minimumIndirectObjects) : null,
            _defaultMaxIndirectObjects = Math.Max(_defaultMaxIndirectObjects, minimumIndirectObjects),
            MaxRawStreamBytes = Math.Max(MaxRawStreamBytes, growth.MinimumRawStreamBytes),
            MaxDecodedStreamBytes = Math.Max(MaxDecodedStreamBytes, growth.MinimumDecodedStreamBytes),
            MaxTotalDecodedStreamBytes = SaturatingAdd(MaxTotalDecodedStreamBytes, growth.AdditionalTotalDecodedStreamBytes),
            MaxPageContentBytes = SaturatingAdd(MaxPageContentBytes, growth.AdditionalPageContentBytes),
            MaxRetainedContentBytes = SaturatingAdd(MaxRetainedContentBytes, growth.AdditionalRetainedContentBytes),
            MaxActualTextCharacters = MaxActualTextCharacters,
            MaxDecodedTextCharacters = SaturatingAdd(MaxDecodedTextCharacters, growth.AdditionalDecodedTextCharacters),
            MaxTextSearchMatches = MaxTextSearchMatches,
            MaxTextSearchFlowComparisons = MaxTextSearchFlowComparisons,
            MaxTextSearchTableDetectionWork = MaxTextSearchTableDetectionWork,
            MaxObjectCharacters = Math.Max(MaxObjectCharacters, growth.MinimumObjectCharacters),
            MaxTokensPerObject = Math.Max(MaxTokensPerObject, growth.MinimumTokensPerObject),
            MaxObjectNestingDepth = Math.Max(MaxObjectNestingDepth, growth.MinimumObjectNestingDepth),
            MaxObjectParsingTime = MaxObjectParsingTime,
            MaxRevisions = SaturatingAdd(MaxRevisions, growth.AdditionalRevisions),
            MaxPageTreeNodes = MaxPageTreeNodes,
            MaxPageTreeDepth = MaxPageTreeDepth,
            MaxPages = MaxPages,
            MaxFormFields = SaturatingAdd(MaxFormFields, growth.AdditionalFormFields),
            MaxFormFieldDepth = MaxFormFieldDepth,
            MaxNameTreeNodes = MaxNameTreeNodes,
            MaxNameTreeDepth = MaxNameTreeDepth,
            MaxJavaScriptBytes = MaxJavaScriptBytes,
            MaxJavaScripts = MaxJavaScripts,
            MaxWidgetActions = MaxWidgetActions,
            MaxTotalJavaScriptBytes = MaxTotalJavaScriptBytes,
            MaxAttachments = MaxAttachments,
            MaxTotalAttachmentBytes = MaxTotalAttachmentBytes,
            MaxFormFieldAppearanceStates = MaxFormFieldAppearanceStates,
            MaxAnnotationsPerPage = SaturatingAdd(MaxAnnotationsPerPage, growth.AdditionalAnnotationsPerPage),
            MaxColorSpaceResourcesPerPage = MaxColorSpaceResourcesPerPage,
            MaxFunctionShadingPixels = MaxFunctionShadingPixels,
            MaxFunctionShadingEvaluationWork = MaxFunctionShadingEvaluationWork,
            MaxContentOperations = SaturatingAdd(MaxContentOperations, growth.AdditionalContentOperations),
            MaxContentOperands = SaturatingAdd(MaxContentOperands, growth.AdditionalContentOperands),
            MaxContentNestingDepth = SaturatingAdd(MaxContentNestingDepth, growth.AdditionalContentNestingDepth),
            // Generated wrappers save one graphics state around each content level they add.
            MaxGraphicsStateDepth = SaturatingAdd(MaxGraphicsStateDepth, growth.AdditionalContentNestingDepth),
            MaxPositionedTextCharactersPerPage = MaxPositionedTextCharactersPerPage,
            MaxPositionedTextWorkCharactersPerPage = MaxPositionedTextWorkCharactersPerPage,
            MaxPositionedTextProjectionCharactersPerPage = MaxPositionedTextProjectionCharactersPerPage,
            MaxClippedTextFontCopyWorkPerPage = MaxClippedTextFontCopyWorkPerPage,
            MaxClippingIntersectionWorkPerPage = MaxClippingIntersectionWorkPerPage,
            MaxPrintProductionContexts = SaturatingAdd(MaxPrintProductionContexts, growth.AdditionalPrintProductionContexts),
            MaxPrintProductionOperations = SaturatingAdd(MaxPrintProductionOperations, growth.AdditionalPrintProductionOperations),
            MaxType3GlyphInvocationsPerPage = MaxType3GlyphInvocationsPerPage,
            MaxImageReferenceSteps = MaxImageReferenceSteps
        };
    }

    private static int SaturatingAdd(int value, int added) => value > int.MaxValue - added ? int.MaxValue : value + added;

    private static long SaturatingAdd(long value, long added) => value > long.MaxValue - added ? long.MaxValue : value + added;

    internal static PdfReadLimits ForComposedOutput(
        IReadOnlyList<PdfReadLimits> sources,
        long minimumInputBytes,
        int minimumIndirectObjects) {
        Guard.NotNull(sources, nameof(sources));
        if (sources.Count == 0) throw new ArgumentException("At least one source limit set is required for composed output.", nameof(sources));
        if (minimumInputBytes <= 0) throw new ArgumentOutOfRangeException(nameof(minimumInputBytes), "Minimum input bytes must be positive.");
        if (minimumIndirectObjects <= 0) throw new ArgumentOutOfRangeException(nameof(minimumIndirectObjects), "Minimum indirect objects must be positive.");

        int indirectObjects = Math.Max(minimumIndirectObjects, SaturatingSum(sources, static limits => limits.MaxIndirectObjects));
        return new PdfReadLimits {
            MaxInputBytes = Math.Max(minimumInputBytes, sources.Max(static limits => limits.MaxInputBytes)),
            _maxIndirectObjects = sources.All(static limits => limits._maxIndirectObjects is null) ? null : indirectObjects,
            _defaultMaxIndirectObjects = indirectObjects,
            MaxRawStreamBytes = sources.Max(static limits => limits.MaxRawStreamBytes),
            MaxDecodedStreamBytes = sources.Max(static limits => limits.MaxDecodedStreamBytes),
            MaxTotalDecodedStreamBytes = SaturatingSum(sources, static limits => limits.MaxTotalDecodedStreamBytes),
            MaxPageContentBytes = sources.Max(static limits => limits.MaxPageContentBytes),
            MaxRetainedContentBytes = SaturatingSum(sources, static limits => limits.MaxRetainedContentBytes),
            MaxActualTextCharacters = sources.Max(static limits => limits.MaxActualTextCharacters),
            MaxDecodedTextCharacters = sources.Max(static limits => limits.MaxDecodedTextCharacters),
            MaxTextSearchMatches = SaturatingSum(sources, static limits => limits.MaxTextSearchMatches),
            MaxTextSearchFlowComparisons = sources.Max(static limits => limits.MaxTextSearchFlowComparisons),
            MaxTextSearchTableDetectionWork = sources.Max(static limits => limits.MaxTextSearchTableDetectionWork),
            MaxObjectCharacters = sources.Max(static limits => limits.MaxObjectCharacters),
            MaxTokensPerObject = sources.Max(static limits => limits.MaxTokensPerObject),
            MaxObjectNestingDepth = sources.Max(static limits => limits.MaxObjectNestingDepth),
            MaxObjectParsingTime = TimeSpan.FromTicks(SaturatingSum(sources, static limits => limits.MaxObjectParsingTime.Ticks)),
            MaxRevisions = sources.Max(static limits => limits.MaxRevisions),
            MaxPageTreeNodes = SaturatingSum(sources, static limits => limits.MaxPageTreeNodes),
            MaxPageTreeDepth = sources.Max(static limits => limits.MaxPageTreeDepth),
            MaxPages = SaturatingSum(sources, static limits => limits.MaxPages),
            MaxFormFields = SaturatingSum(sources, static limits => limits.MaxFormFields),
            MaxFormFieldDepth = sources.Max(static limits => limits.MaxFormFieldDepth),
            MaxNameTreeNodes = SaturatingSum(sources, static limits => limits.MaxNameTreeNodes),
            MaxNameTreeDepth = sources.Max(static limits => limits.MaxNameTreeDepth),
            MaxJavaScriptBytes = sources.Max(static limits => limits.MaxJavaScriptBytes),
            MaxJavaScripts = SaturatingSum(sources, static limits => limits.MaxJavaScripts),
            MaxWidgetActions = SaturatingSum(sources, static limits => limits.MaxWidgetActions),
            MaxTotalJavaScriptBytes = SaturatingSum(sources, static limits => limits.MaxTotalJavaScriptBytes),
            MaxAttachments = SaturatingSum(sources, static limits => limits.MaxAttachments),
            MaxTotalAttachmentBytes = SaturatingSum(sources, static limits => limits.MaxTotalAttachmentBytes),
            MaxFormFieldAppearanceStates = sources.Max(static limits => limits.MaxFormFieldAppearanceStates),
            MaxAnnotationsPerPage = sources.Max(static limits => limits.MaxAnnotationsPerPage),
            MaxColorSpaceResourcesPerPage = sources.Max(static limits => limits.MaxColorSpaceResourcesPerPage),
            MaxFunctionShadingPixels = sources.Max(static limits => limits.MaxFunctionShadingPixels),
            MaxFunctionShadingEvaluationWork = sources.Max(static limits => limits.MaxFunctionShadingEvaluationWork),
            MaxContentOperations = sources.Max(static limits => limits.MaxContentOperations),
            MaxContentOperands = sources.Max(static limits => limits.MaxContentOperands),
            MaxContentNestingDepth = sources.Max(static limits => limits.MaxContentNestingDepth),
            MaxGraphicsStateDepth = sources.Max(static limits => limits.MaxGraphicsStateDepth),
            MaxPositionedTextCharactersPerPage = sources.Max(static limits => limits.MaxPositionedTextCharactersPerPage),
            MaxPositionedTextWorkCharactersPerPage = sources.Max(static limits => limits.MaxPositionedTextWorkCharactersPerPage),
            MaxPositionedTextProjectionCharactersPerPage = sources.Max(static limits => limits.MaxPositionedTextProjectionCharactersPerPage),
            MaxClippedTextFontCopyWorkPerPage = sources.Max(static limits => limits.MaxClippedTextFontCopyWorkPerPage),
            MaxClippingIntersectionWorkPerPage = sources.Max(static limits => limits.MaxClippingIntersectionWorkPerPage),
            MaxPrintProductionContexts = SaturatingSum(sources, static limits => limits.MaxPrintProductionContexts),
            MaxPrintProductionOperations = SaturatingSum(sources, static limits => limits.MaxPrintProductionOperations),
            MaxType3GlyphInvocationsPerPage = sources.Max(static limits => limits.MaxType3GlyphInvocationsPerPage),
            MaxImageReferenceSteps = sources.Max(static limits => limits.MaxImageReferenceSteps)
        };
    }

    private static int SaturatingSum(IReadOnlyList<PdfReadLimits> sources, Func<PdfReadLimits, int> selector) {
        long total = 0;
        for (int i = 0; i < sources.Count; i++) {
            total += selector(sources[i]);
            if (total >= int.MaxValue) return int.MaxValue;
        }
        return (int)total;
    }

    private static long SaturatingSum(IReadOnlyList<PdfReadLimits> sources, Func<PdfReadLimits, long> selector) {
        long total = 0;
        for (int i = 0; i < sources.Count; i++) {
            long value = selector(sources[i]);
            if (long.MaxValue - total <= value) return long.MaxValue;
            total += value;
        }
        return total;
    }

    internal PdfReadLimits WithMaximumContainerEntries(
        int maximumContainerEntries,
        long? maximumDecodedStreamBytes = null,
        long? maximumTotalDecodedStreamBytes = null,
        long? maximumTotalAttachmentBytes = null,
        bool preserveExistingDecodedStreamLimit = true,
        long? maximumRawStreamBytes = null,
        bool preserveExistingRawStreamLimit = true) {
        if (maximumContainerEntries <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maximumContainerEntries), maximumContainerEntries, "Maximum container entries must be positive.");
        }
        if (maximumDecodedStreamBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maximumDecodedStreamBytes), maximumDecodedStreamBytes, "Maximum decoded stream bytes must be positive.");
        }
        if (maximumTotalDecodedStreamBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maximumTotalDecodedStreamBytes), maximumTotalDecodedStreamBytes, "Maximum aggregate decoded stream bytes must be positive.");
        }
        if (maximumTotalAttachmentBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maximumTotalAttachmentBytes), maximumTotalAttachmentBytes, "Maximum aggregate attachment bytes must be positive.");
        }
        if (maximumRawStreamBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maximumRawStreamBytes), maximumRawStreamBytes, "Maximum raw stream bytes must be positive.");
        }
        int requestedRawStreamBytes = maximumRawStreamBytes.HasValue
            ? (int)Math.Min(maximumRawStreamBytes.Value, int.MaxValue)
            : MaxRawStreamBytes;
        int effectiveRawStreamBytes = preserveExistingRawStreamLimit
            ? Math.Min(MaxRawStreamBytes, requestedRawStreamBytes)
            : requestedRawStreamBytes;
        int requestedDecodedStreamBytes = maximumDecodedStreamBytes.HasValue
            ? (int)Math.Min(maximumDecodedStreamBytes.Value, int.MaxValue)
            : MaxDecodedStreamBytes;
        int effectiveDecodedStreamBytes = preserveExistingDecodedStreamLimit
            ? Math.Min(MaxDecodedStreamBytes, requestedDecodedStreamBytes)
            : requestedDecodedStreamBytes;
        return new PdfReadLimits {
            MaxInputBytes = MaxInputBytes,
            MaxIndirectObjects = Math.Min(_maxIndirectObjects ?? int.MaxValue, maximumContainerEntries),
            MaxRawStreamBytes = effectiveRawStreamBytes,
            MaxDecodedStreamBytes = effectiveDecodedStreamBytes,
            MaxTotalDecodedStreamBytes = maximumTotalDecodedStreamBytes ?? maximumDecodedStreamBytes
                ?? MaxTotalDecodedStreamBytes,
            MaxPageContentBytes = MaxPageContentBytes,
            MaxRetainedContentBytes = MaxRetainedContentBytes,
            MaxActualTextCharacters = MaxActualTextCharacters,
            MaxDecodedTextCharacters = MaxDecodedTextCharacters,
            MaxTextSearchMatches = MaxTextSearchMatches,
            MaxTextSearchFlowComparisons = MaxTextSearchFlowComparisons,
            MaxTextSearchTableDetectionWork = MaxTextSearchTableDetectionWork,
            MaxObjectCharacters = MaxObjectCharacters,
            MaxTokensPerObject = MaxTokensPerObject,
            MaxObjectNestingDepth = MaxObjectNestingDepth,
            MaxObjectParsingTime = MaxObjectParsingTime,
            MaxRevisions = Math.Min(MaxRevisions, maximumContainerEntries),
            MaxPageTreeNodes = Math.Min(MaxPageTreeNodes, maximumContainerEntries),
            MaxPageTreeDepth = MaxPageTreeDepth,
            MaxPages = Math.Min(MaxPages, maximumContainerEntries),
            MaxFormFields = Math.Min(MaxFormFields, maximumContainerEntries),
            MaxFormFieldDepth = MaxFormFieldDepth,
            MaxNameTreeNodes = Math.Min(MaxNameTreeNodes, maximumContainerEntries),
            MaxNameTreeDepth = MaxNameTreeDepth,
            MaxJavaScriptBytes = MaxJavaScriptBytes,
            MaxJavaScripts = Math.Min(MaxJavaScripts, maximumContainerEntries),
            MaxWidgetActions = Math.Min(MaxWidgetActions, maximumContainerEntries),
            MaxTotalJavaScriptBytes = MaxTotalJavaScriptBytes,
            MaxAttachments = Math.Min(MaxAttachments, maximumContainerEntries),
            MaxTotalAttachmentBytes = maximumTotalAttachmentBytes ?? MaxTotalAttachmentBytes,
            MaxFormFieldAppearanceStates = Math.Min(MaxFormFieldAppearanceStates, maximumContainerEntries),
            MaxAnnotationsPerPage = Math.Min(MaxAnnotationsPerPage, maximumContainerEntries),
            MaxColorSpaceResourcesPerPage = Math.Min(MaxColorSpaceResourcesPerPage, maximumContainerEntries),
            MaxFunctionShadingPixels = MaxFunctionShadingPixels,
            MaxFunctionShadingEvaluationWork = MaxFunctionShadingEvaluationWork,
            MaxContentOperations = MaxContentOperations,
            MaxContentOperands = MaxContentOperands,
            MaxContentNestingDepth = MaxContentNestingDepth,
            MaxGraphicsStateDepth = MaxGraphicsStateDepth,
            MaxPositionedTextCharactersPerPage = MaxPositionedTextCharactersPerPage,
            MaxPositionedTextWorkCharactersPerPage = MaxPositionedTextWorkCharactersPerPage,
            MaxPositionedTextProjectionCharactersPerPage = MaxPositionedTextProjectionCharactersPerPage,
            MaxClippedTextFontCopyWorkPerPage = MaxClippedTextFontCopyWorkPerPage,
            MaxClippingIntersectionWorkPerPage = MaxClippingIntersectionWorkPerPage,
            MaxPrintProductionContexts = MaxPrintProductionContexts,
            MaxPrintProductionOperations = MaxPrintProductionOperations,
            MaxType3GlyphInvocationsPerPage = MaxType3GlyphInvocationsPerPage,
            MaxImageReferenceSteps = Math.Min(MaxImageReferenceSteps, maximumContainerEntries)
        };
    }

    internal void Validate() {
        if (MaxInputBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), MaxInputBytes, "Maximum input bytes must be positive.");
        }

        if (MaxIndirectObjects <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxIndirectObjects), MaxIndirectObjects, "Maximum indirect objects must be positive.");
        }

        if (MaxRawStreamBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxRawStreamBytes), MaxRawStreamBytes, "Maximum raw stream bytes must be positive.");
        }

        if (MaxDecodedStreamBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxDecodedStreamBytes), MaxDecodedStreamBytes, "Maximum decoded stream bytes must be positive.");
        }

        if (MaxTotalDecodedStreamBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxTotalDecodedStreamBytes), MaxTotalDecodedStreamBytes, "Maximum aggregate decoded stream bytes must be positive.");
        }

        ValidatePositive(MaxPageContentBytes, nameof(MaxPageContentBytes), "Maximum aggregate page content bytes must be positive.");
        if (MaxRetainedContentBytes <= 0L) {
            throw new ArgumentOutOfRangeException(nameof(MaxRetainedContentBytes), MaxRetainedContentBytes, "Maximum retained content bytes must be positive.");
        }
        ValidatePositive(MaxActualTextCharacters, nameof(MaxActualTextCharacters), "Maximum ActualText characters must be positive.");
        ValidatePositive(MaxDecodedTextCharacters, nameof(MaxDecodedTextCharacters), "Maximum decoded text characters must be positive.");
        ValidatePositive(MaxTextSearchMatches, nameof(MaxTextSearchMatches), "Maximum text-search matches must be positive.");
        ValidatePositive(MaxTextSearchFlowComparisons, nameof(MaxTextSearchFlowComparisons), "Maximum text-search flow comparisons must be positive.");
        ValidatePositive(MaxTextSearchTableDetectionWork, nameof(MaxTextSearchTableDetectionWork), "Maximum text-search table detection work must be positive.");

        if (MaxObjectCharacters <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxObjectCharacters), MaxObjectCharacters, "Maximum object characters must be positive.");
        }

        if (MaxTokensPerObject <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxTokensPerObject), MaxTokensPerObject, "Maximum tokens per object must be positive.");
        }

        if (MaxObjectNestingDepth <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxObjectNestingDepth), MaxObjectNestingDepth, "Maximum object nesting depth must be positive.");
        }

        if (MaxObjectParsingTime <= TimeSpan.Zero) {
            throw new ArgumentOutOfRangeException(nameof(MaxObjectParsingTime), MaxObjectParsingTime, "Maximum object parsing time must be positive.");
        }

        ValidatePositive(MaxRevisions, nameof(MaxRevisions), "Maximum revisions must be positive.");
        ValidatePositive(MaxPageTreeNodes, nameof(MaxPageTreeNodes), "Maximum page-tree nodes must be positive.");
        ValidatePositive(MaxPageTreeDepth, nameof(MaxPageTreeDepth), "Maximum page-tree depth must be positive.");
        ValidatePositive(MaxPages, nameof(MaxPages), "Maximum pages must be positive.");
        ValidatePositive(MaxFormFields, nameof(MaxFormFields), "Maximum form fields must be positive.");
        ValidatePositive(MaxFormFieldDepth, nameof(MaxFormFieldDepth), "Maximum form-field depth must be positive.");
        ValidatePositive(MaxNameTreeNodes, nameof(MaxNameTreeNodes), "Maximum name-tree nodes must be positive.");
        ValidatePositive(MaxNameTreeDepth, nameof(MaxNameTreeDepth), "Maximum name-tree depth must be positive.");
        ValidatePositive(MaxJavaScriptBytes, nameof(MaxJavaScriptBytes), "Maximum document JavaScript bytes must be positive.");
        ValidatePositive(MaxJavaScripts, nameof(MaxJavaScripts), "Maximum document JavaScript entries must be positive.");
        ValidatePositive(MaxWidgetActions, nameof(MaxWidgetActions), "Maximum widget action nodes must be positive.");
        if (MaxTotalJavaScriptBytes <= 0L) {
            throw new ArgumentOutOfRangeException(nameof(MaxTotalJavaScriptBytes), MaxTotalJavaScriptBytes, "Maximum aggregate document JavaScript bytes must be positive.");
        }
        ValidatePositive(MaxAttachments, nameof(MaxAttachments), "Maximum attachments must be positive.");
        if (MaxTotalAttachmentBytes <= 0L) {
            throw new ArgumentOutOfRangeException(nameof(MaxTotalAttachmentBytes), MaxTotalAttachmentBytes, "Maximum aggregate attachment bytes must be positive.");
        }
        ValidatePositive(MaxFormFieldAppearanceStates, nameof(MaxFormFieldAppearanceStates), "Maximum form-field appearance states must be positive.");
        ValidatePositive(MaxAnnotationsPerPage, nameof(MaxAnnotationsPerPage), "Maximum annotations per page must be positive.");
        ValidatePositive(MaxColorSpaceResourcesPerPage, nameof(MaxColorSpaceResourcesPerPage), "Maximum color-space resources per page must be positive.");
        ValidatePositive(MaxFunctionShadingPixels, nameof(MaxFunctionShadingPixels), "Function shading pixel limit must be positive.");
        ValidatePositive(MaxFunctionShadingEvaluationWork, nameof(MaxFunctionShadingEvaluationWork), "Function shading work limit must be positive.");
        ValidatePositive(MaxContentOperations, nameof(MaxContentOperations), "Maximum content operations must be positive.");
        ValidatePositive(MaxContentOperands, nameof(MaxContentOperands), "Maximum content operands must be positive.");
        ValidatePositive(MaxContentNestingDepth, nameof(MaxContentNestingDepth), "Maximum content nesting depth must be positive.");
        ValidatePositive(MaxGraphicsStateDepth, nameof(MaxGraphicsStateDepth), "Maximum graphics-state depth must be positive.");
        ValidatePositive(MaxPositionedTextCharactersPerPage, nameof(MaxPositionedTextCharactersPerPage), "Maximum positioned text characters per page must be positive.");
        ValidatePositive(MaxPositionedTextWorkCharactersPerPage, nameof(MaxPositionedTextWorkCharactersPerPage), "Maximum positioned text work characters per page must be positive.");
        ValidatePositive(MaxPositionedTextProjectionCharactersPerPage, nameof(MaxPositionedTextProjectionCharactersPerPage), "Maximum positioned text projection characters per page must be positive.");
        ValidatePositive(MaxClippedTextFontCopyWorkPerPage, nameof(MaxClippedTextFontCopyWorkPerPage), "Maximum clipped text font-copy work per page must be positive.");
        if (MaxClippingIntersectionWorkPerPage <= 0L) {
            throw new ArgumentOutOfRangeException(nameof(MaxClippingIntersectionWorkPerPage), MaxClippingIntersectionWorkPerPage, "Maximum clipping intersection work per page must be positive.");
        }
        ValidatePositive(MaxPrintProductionContexts, nameof(MaxPrintProductionContexts), "Maximum PDF/X content contexts must be positive.");
        ValidatePositive(MaxPrintProductionOperations, nameof(MaxPrintProductionOperations), "Maximum PDF/X content operations must be positive.");
        ValidatePositive(MaxType3GlyphInvocationsPerPage, nameof(MaxType3GlyphInvocationsPerPage), "Maximum Type 3 glyph invocations per page must be positive.");
        ValidatePositive(MaxImageReferenceSteps, nameof(MaxImageReferenceSteps), "Maximum image reference steps must be positive.");
    }

    private static void ValidatePositive(int value, string parameterName, string message) {
        if (value <= 0) {
            throw new ArgumentOutOfRangeException(parameterName, value, message);
        }
    }
}
