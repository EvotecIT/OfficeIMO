using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Represents a single page parsed from the PDF.
/// Provides access to plain text and basic text spans based on content stream operators.
/// </summary>
public sealed partial class PdfReadPage {
    // A page found through the page tree keeps its object and builds the dictionary when the page is first read.
    private PdfDictionary? _pageDict;
    private readonly PdfIndirectObject? _pageObject;
    private readonly Dictionary<int, PdfIndirectObject> _objects;
    private readonly int _maxDecodedStreamBytes;
    private readonly PdfReadLimits _limits;
    private readonly PdfFontResourceCache _fontResourceCache;
    private readonly PdfDecodedStreamBudget _annotationStreams;
    private readonly bool _includeArtifactText;
    private readonly bool _preferToUnicode;
    private readonly bool _useWinAnsiFallback;
    private readonly bool _adjustKerningFromTJ;
    private readonly Action? _demandTextExtraction;
    private readonly Action<string>? _demandContentExtraction;
    private readonly PdfOutputIntentColorTransform? _outputIntentColorTransform;
    private readonly PdfPageOptionalContentVisibility.DocumentState _optionalContentVisibilityState;
    // Per-page caches and locks are created on first use, so a page that is never read stays small.
    private PdfReadCache<bool>? _hasOutputIntentCompositionInteraction;
    private PdfReadCache<PdfDictionary?>? _acroForm;

    internal PdfDictionary PageDictionary => Volatile.Read(ref _pageDict) ?? BuildPageDictionary();

    private PdfDictionary BuildPageDictionary() {
        // The object returns the same value to every reader, so racing readers publish the same dictionary.
        PdfDictionary dictionary = _pageObject!.Value as PdfDictionary ??
            throw new InvalidOperationException("Page object " + ObjectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " no longer reads as a dictionary. The PDF source changed after the document was loaded.");
        Volatile.Write(ref _pageDict, dictionary);
        return dictionary;
    }

    internal PdfReadPage(int objectNumber, PdfDictionary pageDict, Dictionary<int, PdfIndirectObject> objects)
        : this(objectNumber, pageDict, objects, new PdfReadLimits(), new PdfFontResourceCache()) { }

    internal PdfReadPage(
        int objectNumber,
        PdfDictionary pageDict,
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadLimits limits,
        PdfFontResourceCache fontResourceCache,
        Action? demandTextExtraction = null,
        Action<string>? demandContentExtraction = null,
        bool includeArtifactText = false,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null,
        PdfPageOptionalContentVisibility.DocumentState? optionalContentVisibilityState = null,
        bool preferToUnicode = true, bool useWinAnsiFallback = true, bool adjustKerningFromTJ = true, PdfDecodedStreamBudget? annotationStreams = null)
        : this(objectNumber, pageDict, null, objects, limits, fontResourceCache,
            demandTextExtraction, demandContentExtraction, includeArtifactText, outputIntentColorTransform,
            optionalContentVisibilityState, preferToUnicode, useWinAnsiFallback, adjustKerningFromTJ, annotationStreams) { }

    /// <summary>Creates a page whose dictionary is built from <paramref name="pageObject"/> when the page is first read.</summary>
    internal PdfReadPage(
        int objectNumber,
        PdfIndirectObject pageObject,
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadLimits limits,
        PdfFontResourceCache fontResourceCache,
        Action? demandTextExtraction,
        Action<string>? demandContentExtraction,
        bool includeArtifactText,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        PdfPageOptionalContentVisibility.DocumentState? optionalContentVisibilityState,
        bool preferToUnicode, bool useWinAnsiFallback, bool adjustKerningFromTJ, PdfDecodedStreamBudget? annotationStreams = null)
        : this(objectNumber, null, pageObject, objects, limits, fontResourceCache,
            demandTextExtraction, demandContentExtraction, includeArtifactText, outputIntentColorTransform,
            optionalContentVisibilityState, preferToUnicode, useWinAnsiFallback, adjustKerningFromTJ, annotationStreams) { }

    private PdfReadPage(
        int objectNumber,
        PdfDictionary? pageDict,
        PdfIndirectObject? pageObject,
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadLimits limits,
        PdfFontResourceCache fontResourceCache,
        Action? demandTextExtraction,
        Action<string>? demandContentExtraction,
        bool includeArtifactText,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        PdfPageOptionalContentVisibility.DocumentState? optionalContentVisibilityState,
        bool preferToUnicode, bool useWinAnsiFallback, bool adjustKerningFromTJ, PdfDecodedStreamBudget? annotationStreams = null) {
        ObjectNumber = objectNumber;
        _pageDict = pageDict;
        _pageObject = pageObject;
        _objects = objects;
        _limits = limits;
        _fontResourceCache = fontResourceCache;
        _annotationStreams = annotationStreams ?? new PdfDecodedStreamBudget(limits);
        _includeArtifactText = includeArtifactText;
        _preferToUnicode = preferToUnicode;
        _useWinAnsiFallback = useWinAnsiFallback;
        _adjustKerningFromTJ = adjustKerningFromTJ;
        _maxDecodedStreamBytes = limits.MaxDecodedStreamBytes;
        _demandTextExtraction = demandTextExtraction;
        _demandContentExtraction = demandContentExtraction;
        _outputIntentColorTransform = outputIntentColorTransform;
        _optionalContentVisibilityState = optionalContentVisibilityState ??
            PdfPageOptionalContentVisibility.CreateDocumentState(
                PdfSyntax.FindCatalog(objects),
                objects,
                limits.MaxContentNestingDepth);
    }

    internal PdfReadPage WithOptionalContentVisibility(PdfPageOptionalContentVisibility.DocumentState state) =>
        new PdfReadPage(ObjectNumber, Volatile.Read(ref _pageDict), _pageObject, _objects, _limits, _fontResourceCache,
            _demandTextExtraction, _demandContentExtraction, _includeArtifactText,
            _outputIntentColorTransform, state, _preferToUnicode, _useWinAnsiFallback, _adjustKerningFromTJ, _annotationStreams) {
            IsMissingFromSource = IsMissingFromSource
        };

    private PdfOutputIntentColorTransform? EffectiveOutputIntentColorTransform =>
        _outputIntentColorTransform != null && !GetOutputIntentCompositionInteraction(CancellationToken.None)
            ? _outputIntentColorTransform
            : null;

    internal bool HasEffectiveOutputIntentColorTransform =>
        EffectiveOutputIntentColorTransform?.IsSupported == true;

    /// <summary>Underlying object number for the page.</summary>
    public int ObjectNumber { get; }

    /// <summary>True for the empty page that stands in for one whose object is damaged or missing.</summary>
    internal bool IsMissingFromSource { get; set; }

    /// <summary>Extracts plain text from this page without column reordering.</summary>
    public string ExtractText() => ExtractText(System.Threading.CancellationToken.None);

    internal string ExtractText(System.Threading.CancellationToken cancellationToken, bool keepReadableContent = false) {
        cancellationToken.ThrowIfCancellationRequested();
        // Plain text does not expose editing evidence; retain the full interpretation and layout. Keeping readable
        // content leaves out runs whose codes have no Unicode mapping and damaged page content streams.
        _demandTextExtraction?.Invoke();
        PdfTextSpan.PlainBuffer spans = PdfTextSpan.PlainBuffer.Rent();
        try {
            CollectPageTextSpans(spans, _includeArtifactText, includeHiddenOptionalContent: false, preserveGlyphText: false,
                requireMappedText: false, ignoreActualText: false, keepReadableContent ? static (_, _) => { } : null,
                retainEditingEvidence: false, skipUndecodableContentStreams: keepReadableContent, cancellationToken);
            return LayOutPlainText(spans, cancellationToken);
        } finally {
            PdfTextSpan.PlainBuffer.Return(spans);
        }
    }

    private string LayOutPlainText(List<PdfTextSpan> spans, System.Threading.CancellationToken cancellationToken) {
        var opts = new TextLayoutEngine.Options { ForceSingleColumn = true };
        var lines = TextLayoutEngine.BuildLines(
            PdfVerticalText.Turn(PdfSeparateMarks.Attach(spans)),
            opts,
            consumeWork: null,
            cancellationCheck: cancellationToken.ThrowIfCancellationRequested);
        cancellationToken.ThrowIfCancellationRequested();
        // Text drawn at a quarter turn is read in its own frame; page-space Y would reverse or scramble the lines.
        List<TextLayoutEngine.TextLine> rotated = TextLayoutEngine.OrderByDominantQuarterTurn(lines);
        if (ReferenceEquals(rotated, lines)) rotated = TextLayoutEngine.OrderTurnedBlocks(lines);
        if (!ReferenceEquals(rotated, lines)) return TextLayoutEngine.EmitOrderedText(rotated);
        return TextLayoutEngine.EmitText(lines, TextLayoutEngine.DetectColumns(lines, GetTextPageSize().Width, opts), null);
    }

    /// <summary>
    /// Reads the page size from the CropBox (or MediaBox).
    /// Falls back to 612x792 points (US Letter) when neither box is present or valid.
    /// </summary>
    public OfficePageSize GetPageSize() {
        (double width, double height) = GetPageSizeInPoints();
        return new OfficePageSize(OfficeLength.Points(width), OfficeLength.Points(height));
    }

    /// <summary>Page width and height in points, without rounding to document length units.</summary>
    internal (double Width, double Height) GetPageSizeInPoints() => GetPageSize(GetGeometry());

    /// <summary>Returns page size using geometry already read for the same page snapshot.</summary>
    internal static (double Width, double Height) GetPageSize(PdfPageGeometry geometry) {
        Guard.NotNull(geometry, nameof(geometry));
        PdfPageBox box = GetPageBoundaryBox(geometry);
        return (box.Width, box.Height);
    }

    /// <summary>
    /// Page extent used to order and position extracted text. A CropBox that does not intersect the MediaBox leaves
    /// no visible area to map, but the page's text is still content: it is laid out on the MediaBox instead.
    /// Visual and interaction geometry keep refusing such pages.
    /// </summary>
    internal (double Width, double Height) GetTextPageSize() {
        PdfPageGeometry geometry = GetGeometry();
        return geometry.HasEmptyEffectiveBoxIntersection && geometry.MediaBox is PdfPageBox mediaBox
            ? (mediaBox.Width, mediaBox.Height)
            : GetPageSize(geometry);
    }

    internal (double Width, double Height) GetVisualPageSize() {
        PdfPageBox pageBox = GetPageBoundaryBox();
        return PdfVisualCoordinateMapper.GetVisualSize(pageBox, RotationDegrees, GetEffectiveUserUnit());
    }

    internal Matrix2D GetVisualPageTransform() =>
        PdfVisualCoordinateMapper.CreateTransform(GetPageBoundaryBox(), RotationDegrees, GetEffectiveUserUnit());

    internal PdfVisualBounds TransformBoundsToVisual(double left, double bottom, double right, double top) =>
        PdfVisualCoordinateMapper.TransformBounds(GetPageBoundaryBox(), RotationDegrees, left, bottom, right, top, GetEffectiveUserUnit());

    /// <summary>Reads the page box, rotation and user unit once for callers that map many bounds.</summary>
    internal (PdfPageBox Box, int RotationDegrees, double UserUnit) GetVisualMapping() =>
        (GetPageBoundaryBox(), RotationDegrees, GetEffectiveUserUnit());

    internal PdfVisualBounds TransformVisualBoundsToUser(double left, double top, double right, double bottom) =>
        PdfVisualCoordinateMapper.TransformVisualBoundsToUser(GetPageBoundaryBox(), RotationDegrees, left, top, right, bottom, GetEffectiveUserUnit());

    private double GetEffectiveUserUnit() => TryReadDirectPositiveNumber("UserUnit") ?? 1D;

    internal (double Width, double Height) GetInteractionPageSize() => GetVisualPageSize();

    internal (double X, double Y) TransformPointToVisual(double x, double y) => GetVisualPageTransform().Transform(x, y);

    internal IReadOnlyList<PdfTextSpan> GetInteractionTextSpans() =>
        GetInteractionTextSpans(int.MaxValue, int.MaxValue, default);

    internal IReadOnlyList<PdfTextSpan> GetInteractionTextSpans(int maximumSpans, int maximumCharacters,
        CancellationToken cancellationToken, Action<PdfUnsupportedTextMappingException, int?>? onUnmappableText = null,
        string spanLimitName = "InteractionTextSpans", string characterLimitName = "InteractionTextCharacters") {
        cancellationToken.ThrowIfCancellationRequested();
        _demandTextExtraction?.Invoke();
        (double Width, double Height) size = GetVisualPageSize();
        long spanCount = 0;
        long characterCount = 0;
        void ChargeSpan(int characters) {
            cancellationToken.ThrowIfCancellationRequested();
            if (++spanCount > maximumSpans)
                throw PdfReadLimit.Exceeded(spanLimitName, maximumSpans, spanCount);
            characterCount += characters;
            if (characterCount > maximumCharacters)
                throw PdfReadLimit.Exceeded(characterLimitName, maximumCharacters, characterCount);
        }
        var nativeBudget = new TextContentParser.TextOutputBudget(
            Math.Min(_limits.MaxActualTextCharacters, maximumCharacters),
            Math.Min(_limits.MaxDecodedTextCharacters, maximumCharacters),
            maximumCharacters < _limits.MaxActualTextCharacters ? characterLimitName : nameof(PdfReadLimits.MaxActualTextCharacters),
            maximumCharacters < _limits.MaxDecodedTextCharacters ? characterLimitName : nameof(PdfReadLimits.MaxDecodedTextCharacters));
        return GetVisualTextSpans(
            size.Height,
            GetVisualPageTransform(),
            textOutputBudget: nativeBudget,
            useLogicalTextFilters: true,
            includeArtifactText: true,
            onTextSpan: ChargeSpan,
            cancellationCheck: cancellationToken.ThrowIfCancellationRequested,
            onUnmappableText: onUnmappableText);
    }

    // Only MediaBox and CropBox decide the boundary box, so skip reading the rest of the page geometry.
    private PdfPageBox GetPageBoundaryBox() {
        PdfObject? mediaValue = GetInheritedValue("MediaBox");
        PdfObject? cropValue = GetInheritedValue("CropBox");
        // Visual mapping asks for the box once per bound; reuse it while both entries are the same objects.
        PageBoundaryMemo? memo = Volatile.Read(ref _pageBoundaryMemo);
        if (memo is not null && memo.Matches(mediaValue, cropValue)) return memo.Box;
        TryReadPageBox("MediaBox", mediaValue, out PdfPageBox? mediaBox);
        TryReadPageBox("CropBox", cropValue, out PdfPageBox? cropBox);
        PdfPageBox box = GetPageBoundaryBox(new PdfPageGeometry(mediaBox, cropBox, null, null, null, null, null, null, null,
            hasMetadata: false, metadataObjectNumber: null, hasPieceInfo: false));
        Volatile.Write(ref _pageBoundaryMemo, new PageBoundaryMemo(mediaValue, cropValue, box));
        return box;
    }

    private PageBoundaryMemo? _pageBoundaryMemo;

    /// <summary>
    /// The boundary box read from the page's MediaBox and CropBox entries, valid while both entries and their
    /// array items are still the same objects.
    /// </summary>
    private sealed class PageBoundaryMemo {
        private readonly PdfObject? _media;
        private readonly PdfObject? _crop;
        private readonly PdfObject?[] _mediaItems;
        private readonly PdfObject?[] _cropItems;

        internal PageBoundaryMemo(PdfObject? media, PdfObject? crop, PdfPageBox box) {
            _media = media;
            _crop = crop;
            _mediaItems = Snapshot(media);
            _cropItems = Snapshot(crop);
            Box = box;
        }

        internal PdfPageBox Box { get; }

        internal bool Matches(PdfObject? media, PdfObject? crop) =>
            ReferenceEquals(media, _media) && ReferenceEquals(crop, _crop) &&
            SameItems(media, _mediaItems) && SameItems(crop, _cropItems);

        private static PdfObject?[] Snapshot(PdfObject? value) =>
            value is PdfArray array ? array.Items.ToArray() : Array.Empty<PdfObject?>();

        private static bool SameItems(PdfObject? value, PdfObject?[] items) {
            if (value is not PdfArray array) return items.Length == 0;
            if (array.Items.Count != items.Length) return false;
            for (int index = 0; index < items.Length; index++) {
                if (!ReferenceEquals(array.Items[index], items[index])) return false;
            }
            return true;
        }
    }

    private static PdfPageBox GetPageBoundaryBox(PdfPageGeometry geometry) {
        if (geometry.EffectiveBox is PdfPageBox effectiveBox) return effectiveBox;
        if (geometry.HasEmptyEffectiveBoxIntersection) throw new InvalidOperationException("The page CropBox does not intersect its MediaBox; visual and interaction geometry cannot be mapped safely.");

        return new PdfPageBox("MediaBox", 0D, 0D, 612D, 792D);
    }
    /// <summary>Gets inherited page rotation in degrees normalized to 0, 90, 180, or 270.</summary>
    public int RotationDegrees {
        get {
            var rotate = GetInheritedValue("Rotate");
            if (rotate is PdfNumber number) {
                int degrees = (int)Math.Round(number.Value);
                degrees %= 360;
                if (degrees < 0) {
                    degrees += 360;
                }

                return degrees;
            }

            return 0;
        }
    }

    /// <summary>Gets positioned text and font information in drawing order.</summary>
    /// <remarks>Drawing order can differ from reading order. Use <see cref="ExtractText()"/> or
    /// the document's structured read result for logical text.</remarks>
    public IReadOnlyList<PdfTextSpan> GetTextSpans() {
        var spans = GetTextSpans(_includeArtifactText, default);
        // Collection visits each form after its parent. Interleave those streams
        // by invocation path, retaining the order within a single show operator.
        for (int index = 1; index < spans.Count; index++) {
            if (spans[index - 1].ContentOrderKey?.CompareTo(spans[index].ContentOrderKey) > 0) {
                return spans.OrderBy(span => span.ContentOrderKey).ToArray();
            }
        }
        return spans;
    }

    internal IReadOnlyList<PdfTextSpan> GetTextSpans(bool includeArtifactText) {
        return GetTextSpans(includeArtifactText, default);
    }

    internal IReadOnlyList<PdfTextSpan> GetTextSpans(System.Threading.CancellationToken cancellationToken,
        Action<PdfUnsupportedTextMappingException, int?>? onUnmappableText = null, Action<double, string>? onArtifactText = null) {
        return GetTextSpans(_includeArtifactText, cancellationToken, onUnmappableText: onUnmappableText, onArtifactText: onArtifactText);
    }

    // Encoded redaction ranges must retain repeated and edge whitespace in glyph arrays.
    internal IReadOnlyList<PdfTextSpan> GetGlyphTextSpans(bool includeHiddenOptionalContent = false, bool ignoreActualText = false,
        System.Threading.CancellationToken cancellationToken = default) {
        IReadOnlyList<PdfTextSpan> spans = GetTextSpans(_includeArtifactText, cancellationToken,
            includeHiddenOptionalContent, preserveGlyphText: true, requireMappedText: true, ignoreActualText: ignoreActualText);
        var runOrdinals = new Dictionary<PdfContentOrderKey, int>();
        foreach (PdfTextSpan span in spans) {
            cancellationToken.ThrowIfCancellationRequested();
            if (span.ContentOrderKey is not PdfContentOrderKey key) continue;
            runOrdinals.TryGetValue(key, out int ordinal);
            span.GlyphSourceRunOrdinal = ordinal;
            runOrdinals[key] = ordinal + 1;
        }
        return spans;
    }

    /// <summary>
    /// Returns visible text spans that this read leaves out because they are marked as artifacts (running headers,
    /// footers and page numbers in tagged PDFs). Returns none without reparsing when the content has no artifacts.
    /// </summary>
    internal IReadOnlyList<PdfTextSpan> GetOmittedArtifactTextSpans(System.Threading.CancellationToken cancellationToken,
        bool recoverDecodableText = false) {
        if (_includeArtifactText) return Array.Empty<PdfTextSpan>();
        var pageContentBudget = new PageContentBudget(this, cancellationToken);
        PdfContentSource content = GetContentStreamSequence(pageContentBudget).Source;
        if (content.IndexOf("/Artifact") < 0 && (content.IndexOf("Do") < 0 ||
            !FormsMentionArtifacts(content, ResolveDictionary(GetInheritedValue("Resources")), pageContentBudget))) {
            return Array.Empty<PdfTextSpan>();
        }
        // These passes compare spans only. Inspection already recorded failures on its logical pass.
        Action<PdfUnsupportedTextMappingException, int?>? ignoreUnmappableText = recoverDecodableText ? static (_, _) => { } : null;
        var retained = new Dictionary<(double X, double Y, double Size, string Text), int>();
        foreach (PdfTextSpan span in GetTextSpans(includeArtifactText: false, cancellationToken,
            onUnmappableText: ignoreUnmappableText, retainEditingEvidence: false)) {
            if (!span.IsVisible || string.IsNullOrWhiteSpace(span.Text)) continue;
            var key = (span.X, span.Y, span.FontSize, span.Text);
            retained[key] = retained.TryGetValue(key, out int count) ? count + 1 : 1;
        }
        var omitted = new List<PdfTextSpan>();
        foreach (PdfTextSpan span in GetTextSpans(includeArtifactText: true, cancellationToken,
            onUnmappableText: ignoreUnmappableText, retainEditingEvidence: false)) {
            if (!span.IsVisible || string.IsNullOrWhiteSpace(span.Text)) continue;
            var key = (span.X, span.Y, span.FontSize, span.Text);
            if (retained.TryGetValue(key, out int count) && count > 0) retained[key] = count - 1;
            else omitted.Add(span);
        }
        return omitted;
    }

    internal IReadOnlyList<PdfTextSpan> GetTextSpans(
        bool includeArtifactText,
        System.Threading.CancellationToken cancellationToken,
        bool includeHiddenOptionalContent = false,
        bool preserveGlyphText = false,
        bool requireMappedText = false,
        bool ignoreActualText = false,
        Action<PdfUnsupportedTextMappingException, int?>? onUnmappableText = null,
        bool retainEditingEvidence = true,
        bool skipUndecodableContentStreams = false,
        Action<double, string>? onArtifactText = null) {
        cancellationToken.ThrowIfCancellationRequested();
        _demandTextExtraction?.Invoke();
        // Spans are collected into a reused buffer and returned as an exact-size copy, so the page's list is not
        // regrown from empty on every read.
        List<PdfTextSpan> spans = RentSpanBuffer();
        try {
            CollectPageTextSpans(spans, includeArtifactText, includeHiddenOptionalContent, preserveGlyphText,
                requireMappedText, ignoreActualText, onUnmappableText, retainEditingEvidence, skipUndecodableContentStreams,
                cancellationToken, onArtifactText);
            return new List<PdfTextSpan>(spans);
        } finally {
            ReturnSpanBuffer(spans);
        }
    }

    private static List<PdfTextSpan> RentSpanBuffer() {
        List<PdfTextSpan> spans = t_pageSpanBuffer ?? new List<PdfTextSpan>();
        t_pageSpanBuffer = null;
        return spans;
    }

    private static void ReturnSpanBuffer(List<PdfTextSpan> spans) {
        spans.Clear();
        if (spans.Capacity <= MaxPooledPageSpanCapacity) t_pageSpanBuffer = spans;
    }

    [ThreadStatic] private static List<PdfTextSpan>? t_pageSpanBuffer;

    /// <summary>The largest buffer kept for the next page read on a thread; larger pages are rare.</summary>
    private const int MaxPooledPageSpanCapacity = 16384;

    private void CollectPageTextSpans(
        List<PdfTextSpan> spans,
        bool includeArtifactText,
        bool includeHiddenOptionalContent,
        bool preserveGlyphText,
        bool requireMappedText,
        bool ignoreActualText,
        Action<PdfUnsupportedTextMappingException, int?>? onUnmappableText,
        bool retainEditingEvidence,
        bool skipUndecodableContentStreams,
        System.Threading.CancellationToken cancellationToken,
        Action<double, string>? onArtifactText = null) {
        var pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        PdfFontResourceSet pageFontResources = _fontResourceCache.GetOrCreate(pageResources, _objects,
            cancellationToken: System.Threading.CancellationToken.None, staysInDocument: spans is PdfTextSpan.PlainBuffer);
        Dictionary<string, Func<byte[], int, string>> pageDecoders = pageFontResources.Decoders;
        Dictionary<string, Func<byte[], double>> pageWidthProviders = pageFontResources.WidthProviders;
        Dictionary<string, PdfFontResource> pageFonts = pageFontResources.Fonts;
        var activeForms = new HashSet<PdfStream>();
        double pageHeight = GetTextPageSize().Height;
        var pageContentBudget = new PageContentBudget(this, cancellationToken) {
            SkipsUndecodableContentStreams = skipUndecodableContentStreams
        };

        PageContentStreamSequence contentSequence = GetContentStreamSequence(pageContentBudget);
        PdfContentSource content = contentSequence.Source;
        if (content.Length > 0) {
            PdfPageInvokedResourceNames? rootInvokedNames = skipUndecodableContentStreams
                ? null
                : CreateRootInvokedResourceNamesFromOperators(content, pageResources);
            // A page that declares color spaces, as many do for every page, still tells which operators paint.
            PdfPageInvokedResourceNames? rootPaint = rootInvokedNames is not null || skipUndecodableContentStreams ||
                _rootInvokedResourceNamesInitialized || content.MayHoldOperator("BI") ? null : new PdfPageInvokedResourceNames();
            CollectTextAndForms(
                content,
                pageResources,
                pageDecoders,
                pageWidthProviders,
                pageFonts,
                spans,
                activeForms,
                pageHeight,
                includeArtifactText: includeArtifactText,
                preserveGlyphText: preserveGlyphText,
                ignoreActualText: ignoreActualText,
                requireMappedText: requireMappedText,
                includeHiddenOptionalContent: includeHiddenOptionalContent,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root,
                contentStreamObjectNumberAtOffset: contentSequence.GetObjectNumber,
                cancellationCheck: cancellationToken.CanBeCanceled
                    ? cancellationToken.ThrowIfCancellationRequested
                    : null,
                visibleColorSpaceNames: () => GetRootVisibleColorSpaceNames(content, pageResources,
                    cancellationToken.CanBeCanceled ? cancellationToken.ThrowIfCancellationRequested : null),
                onUnmappableText: onUnmappableText,
                onArtifactText: onArtifactText,
                retainEditingEvidence: retainEditingEvidence,
                operatorVisitor: (rootInvokedNames ?? rootPaint) is { } observed ? observed.ObserveOperator : null);
            if (rootPaint is not null) Volatile.Write(ref _rootPaintOperators, rootPaint);
            if (rootInvokedNames is not null) {
                lock (RootInvokedResourceNamesSync) {
                    if (!_rootInvokedResourceNamesInitialized) {
                        _rootInvokedResourceNames = rootInvokedNames;
                        _rootInvocationsFromStrictTextDecode = true;
                        _rootInvokedResourceNamesInitialized = true;
                    }
                }
            }
        }
    }

    /// <summary>
    /// A record of the root content's invoked resources that the text pass can fill from the operators it reads, so
    /// the separate invocation parse is not needed. That holds when the parse could report no visible color space:
    /// the page declares none, and the content has no <c>cs</c>/<c>CS</c> operator naming one and no inline image.
    /// The paint flags then depend only on which operators occur. Null when that cannot be shown from the bytes, or
    /// when the record already exists.
    /// </summary>
    private PdfPageInvokedResourceNames? CreateRootInvokedResourceNamesFromOperators(PdfContentSource content, PdfDictionary? resources) {
        if (_rootInvokedResourceNamesInitialized) return null;
        if (resources is not null &&
            ResolveDictionary(resources.Items.TryGetValue("ColorSpace", out PdfObject? colorSpaces) ? colorSpaces : null) is { Items.Count: > 0 }) return null;
        if (content.MayHoldOperator("cs") || content.MayHoldOperator("CS") || content.MayHoldOperator("BI")) return null;
        return new PdfPageInvokedResourceNames();
    }

    internal (double X, double Y) GetPageBoundaryOrigin() {
        PdfPageBox box = GetPageBoundaryBox();
        return (box.Left, box.Bottom);
    }

    /// <summary>Reads simple URI, named-destination, direct-destination, named-action, and remote GoTo link annotations from this page.</summary>
    public IReadOnlyList<PdfLinkAnnotation> GetLinkAnnotations() {
        _demandContentExtraction?.Invoke("link annotation");
        return GetLinkAnnotationsUnchecked();
    }

    internal IReadOnlyList<PdfLinkAnnotation> GetLinkAnnotationsUnchecked(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!PageDictionary.Items.TryGetValue("Annots", out var annotsObject)) {
            return Array.Empty<PdfLinkAnnotation>();
        }

        var annotations = ResolveArray(annotsObject);
        if (annotations is null) {
            return Array.Empty<PdfLinkAnnotation>();
        }
        EnsureAnnotationBudget(annotations);

        var result = new List<PdfLinkAnnotation>();
        foreach (var item in annotations.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            var annotation = ResolveDictionary(item);
            if (annotation is null ||
                annotation.Get<PdfName>("Subtype")?.Name != "Link" ||
                !TryReadRectangle(annotation.Items.TryGetValue("Rect", out var rectObject) ? rectObject : null, out var rect)) {
                continue;
            }

            var action = ResolveDictionary(annotation.Items.TryGetValue("A", out var actionObject) ? actionObject : null);
            TryGetString(annotation.Items.TryGetValue("Contents", out var contentsObject) ? contentsObject : null, out string? contents);

            string? uri = ReadAnnotationUri(action, cancellationToken);
            if (uri != null) {
                result.Add(new PdfLinkAnnotation(uri!, contents, rect.X1, rect.Y1, rect.X2, rect.Y2) {
                    SourceObjectNumber = (item as PdfReference)?.ObjectNumber,
                    QuadRegions = ReadLinkQuadRegions(annotation, rect, cancellationToken)
                });
                continue;
            }

            if (action != null &&
                action.Get<PdfName>("S")?.Name == "GoTo" &&
                TryReadLinkDestination(action.Items.TryGetValue("D", out var actionDestination) ? actionDestination : null, out string? actionDestinationName, out int? actionDestinationPageObjectNumber, out double? actionDestinationTop, out PdfOpenActionDestinationMode? actionDestinationMode, out double? actionDestinationLeft, out double? actionDestinationBottom, out double? actionDestinationRight)) {
                result.Add(new PdfLinkAnnotation(null, actionDestinationName, contents, rect.X1, rect.Y1, rect.X2, rect.Y2, destinationPageObjectNumber: actionDestinationPageObjectNumber, destinationTop: actionDestinationTop, destinationMode: actionDestinationMode, destinationLeft: actionDestinationLeft, destinationBottom: actionDestinationBottom, destinationRight: actionDestinationRight) { SourceObjectNumber = (item as PdfReference)?.ObjectNumber });
                continue;
            }

            if (action != null &&
                action.Get<PdfName>("S")?.Name == "Named" &&
                TryGetNameOrString(action.Items.TryGetValue("N", out var namedActionObject) ? namedActionObject : null, out string? namedAction)) {
                result.Add(new PdfLinkAnnotation(null, null, contents, rect.X1, rect.Y1, rect.X2, rect.Y2, namedAction: namedAction) { SourceObjectNumber = (item as PdfReference)?.ObjectNumber });
                continue;
            }

            if (action != null &&
                action.Get<PdfName>("S")?.Name == "GoToR" &&
                TryReadFileSpecification(action.Items.TryGetValue("F", out var remoteFileObject) ? remoteFileObject : null, out string? remoteFile)) {
                TryReadRemoteDestination(action.Items.TryGetValue("D", out var remoteDestinationObject) ? remoteDestinationObject : null, out string? remoteDestinationName, out int? remoteDestinationPageNumber, out double? remoteDestinationTop, out PdfOpenActionDestinationMode? remoteDestinationMode, out double? remoteDestinationLeft, out double? remoteDestinationBottom, out double? remoteDestinationRight);
                result.Add(new PdfLinkAnnotation(null, null, contents, rect.X1, rect.Y1, rect.X2, rect.Y2, remoteFile: remoteFile, remoteDestinationName: remoteDestinationName, remoteDestinationPageNumber: remoteDestinationPageNumber, remoteDestinationTop: remoteDestinationTop, remoteDestinationMode: remoteDestinationMode, remoteDestinationLeft: remoteDestinationLeft, remoteDestinationBottom: remoteDestinationBottom, remoteDestinationRight: remoteDestinationRight) { SourceObjectNumber = (item as PdfReference)?.ObjectNumber });
                continue;
            }

            if (TryReadLinkDestination(annotation.Items.TryGetValue("Dest", out var directDestination) ? directDestination : null, out string? directDestinationName, out int? directDestinationPageObjectNumber, out double? directDestinationTop, out PdfOpenActionDestinationMode? directDestinationMode, out double? directDestinationLeft, out double? directDestinationBottom, out double? directDestinationRight)) {
                result.Add(new PdfLinkAnnotation(null, directDestinationName, contents, rect.X1, rect.Y1, rect.X2, rect.Y2, destinationPageObjectNumber: directDestinationPageObjectNumber, destinationTop: directDestinationTop, destinationMode: directDestinationMode, destinationLeft: directDestinationLeft, destinationBottom: directDestinationBottom, destinationRight: directDestinationRight) { SourceObjectNumber = (item as PdfReference)?.ObjectNumber });
            }
        }

        return result.AsReadOnly();
    }

    /// <summary>Reads generic annotation metadata from this page.</summary>
    public IReadOnlyList<PdfAnnotation> GetAnnotations() => GetAnnotations(CancellationToken.None);

    internal IReadOnlyList<PdfAnnotation> GetAnnotations(CancellationToken cancellationToken) {
        _demandContentExtraction?.Invoke("annotation");
        return GetAnnotationsUnchecked(cancellationToken);
    }

    internal IReadOnlyList<PdfAnnotation> GetAnnotationsUnchecked(CancellationToken cancellationToken = default) => GetAnnotationsUnchecked(includeUnreadableRectangles: false, cancellationToken);

    internal IReadOnlyList<PdfAnnotation> GetAnnotationsForContentSafety(CancellationToken cancellationToken = default) => GetAnnotationsUnchecked(includeUnreadableRectangles: true, cancellationToken);

    private IReadOnlyList<PdfAnnotation> GetAnnotationsUnchecked(bool includeUnreadableRectangles, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!PageDictionary.Items.TryGetValue("Annots", out var annotsObject)) {
            return Array.Empty<PdfAnnotation>();
        }

        var annotations = ResolveArray(annotsObject);
        if (annotations is null) {
            return Array.Empty<PdfAnnotation>();
        }
        EnsureAnnotationBudget(annotations);

        var result = new List<PdfAnnotation>();
        foreach (var item in annotations.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            int? objectNumber = item is PdfReference reference ? reference.ObjectNumber : null;
            var annotation = ResolveDictionary(item);
            string? subtype = annotation?.Get<PdfName>("Subtype")?.Name;
            if (annotation is null ||
                string.IsNullOrWhiteSpace(subtype)) {
                continue;
            }
            bool hasReadableRectangle = TryReadAnnotationRectangle(
                annotation.Items.TryGetValue("Rect", out var rectObject) ? rectObject : null,
                out var rect);
            if (!hasReadableRectangle && !includeUnreadableRectangles) continue;

            TryGetString(annotation.Items.TryGetValue("Contents", out var contentsObject) ? contentsObject : null, out string? contents);
            bool hasNormalAppearance = HasNormalAppearance(annotation);
            PdfDictionary? appearances = ResolveDictionary(annotation.Items.TryGetValue("AP", out PdfObject? appearancesObject) ? appearancesObject : null);
            PdfObject? normalAppearanceObject = appearances != null && appearances.Items.TryGetValue("N", out PdfObject? normalAppearance)
                ? normalAppearance
                : null;
            annotation.Items.TryGetValue("A", out var actionObject);
            annotation.Items.TryGetValue("AA", out var additionalActionsObject);
            string? actionType = TryReadActionType(actionObject);
            string? uri = ReadAnnotationUri(ResolveDictionary(actionObject), cancellationToken);
            IReadOnlyList<PdfAnnotationAdditionalAction> additionalActions = ReadAdditionalActions(additionalActionsObject, cancellationToken);
            IReadOnlyList<PdfAnnotationChainedAction> chainedActions = ReadAnnotationChainedActions(actionObject, additionalActionsObject, cancellationToken);
            int? flags = TryReadInteger(annotation.Items.TryGetValue("F", out var flagsObject) ? flagsObject : null);
            TryGetString(annotation.Items.TryGetValue("NM", out var nameObject) ? nameObject : null, out string? name);
            TryGetString(annotation.Items.TryGetValue("T", out var titleObject) ? titleObject : null, out string? title);
            TryGetString(annotation.Items.TryGetValue("M", out var modifiedObject) ? modifiedObject : null, out string? modified);
            IReadOnlyList<double> color = ReadNumberArray(annotation.Items.TryGetValue("C", out var colorObject) ? colorObject : null, cancellationToken);
            ReadAnnotationAppearanceMetadata(
                annotation,
                subtype!,
                out string? defaultAppearance,
                out string? defaultStyle,
                out string? richContents,
                out string? richContentsPlainText,
                out double? effectiveFontSize,
                out global::OfficeIMO.OfficeColor? effectiveTextColor,
                out OfficeAlignment? effectiveTextAlign,
                cancellationToken);
            ReadAnnotationVisualStyleMetadata(
                annotation,
                subtype!,
                rect.X2 - rect.X1,
                rect.Y2 - rect.Y1,
                out IReadOnlyList<double> interiorColor,
                out double? opacity,
                out double? borderWidth,
                out string? borderStyle,
                out IReadOnlyList<double> borderDashPattern,
                out string? borderEffectStyle,
                out double? borderEffectIntensity,
                out IReadOnlyList<double> rectangleDifferences,
                out IReadOnlyList<double> calloutLine,
                out string? calloutLineEnding,
                out string? lineStartEnding,
                out string? lineEndEnding,
                cancellationToken);
            ReadAnnotationPathGeometryMetadata(
                annotation,
                out IReadOnlyList<double> quadPoints,
                out IReadOnlyList<double> lineCoordinates,
                out IReadOnlyList<double> vertices,
                out IReadOnlyList<IReadOnlyList<double>> inkList,
                cancellationToken);
            PdfAnnotationReviewInfo? review = ReadAnnotationReviewInfo(annotation);
            string? appearanceState = annotation.Get<PdfName>("AS")?.Name;
            result.Add(new PdfAnnotation(objectNumber, null, subtype!, contents, rect.X1, rect.Y1, rect.X2, rect.Y2, hasNormalAppearance, actionType, additionalActions, chainedActions, flags, name, title, modified, color, defaultAppearance, defaultStyle, richContents, richContentsPlainText, effectiveFontSize, effectiveTextColor, effectiveTextAlign, interiorColor, opacity, borderWidth, borderStyle, borderDashPattern, borderEffectStyle, borderEffectIntensity, rectangleDifferences, calloutLine, calloutLineEnding, lineStartEnding, lineEndEnding, quadPoints, lineCoordinates, vertices, inkList, review, normalAppearanceObject, appearanceState, annotation, hasReadableRectangle, uri));
        }

        return result.Count == 0 ? Array.Empty<PdfAnnotation>() : result.AsReadOnly();
    }

    private bool TryReadAnnotationRectangle(PdfObject? obj, out (double X1, double Y1, double X2, double Y2) rect) {
        rect = default;
        var array = ResolveArray(obj);
        if (array is null || array.Items.Count < 4 ||
            ResolveObject(array.Items[0]) is not PdfNumber x1 ||
            ResolveObject(array.Items[1]) is not PdfNumber y1 ||
            ResolveObject(array.Items[2]) is not PdfNumber x2 ||
            ResolveObject(array.Items[3]) is not PdfNumber y2) {
            return false;
        }

        double left = Math.Min(x1.Value, x2.Value);
        double right = Math.Max(x1.Value, x2.Value);
        double bottom = Math.Min(y1.Value, y2.Value);
        double top = Math.Max(y1.Value, y2.Value);
        if (double.IsNaN(left) || double.IsInfinity(left) ||
            double.IsNaN(right) || double.IsInfinity(right) ||
            double.IsNaN(bottom) || double.IsInfinity(bottom) ||
            double.IsNaN(top) || double.IsInfinity(top)) {
            return false;
        }

        rect = (left, bottom, right, top);
        return true;
    }

    private PdfAnnotationReviewInfo? ReadAnnotationReviewInfo(PdfDictionary annotation) {
        int? inReplyToObjectNumber = annotation.Items.TryGetValue("IRT", out PdfObject? replyObject) && replyObject is PdfReference replyReference
            ? replyReference.ObjectNumber
            : null;
        string? replyType = annotation.Get<PdfName>("RT")?.Name;
        string? state = annotation.Get<PdfName>("State")?.Name;
        string? stateModel = annotation.Get<PdfName>("StateModel")?.Name;
        TryGetString(annotation.Items.TryGetValue("Subj", out PdfObject? subjectObject) ? subjectObject : null, out string? subject);
        string? intent = annotation.Get<PdfName>("IT")?.Name;
        if (!inReplyToObjectNumber.HasValue && replyType is null && state is null && stateModel is null && subject is null && intent is null) {
            return null;
        }

        return new PdfAnnotationReviewInfo(inReplyToObjectNumber, replyType, state, stateModel, subject, intent);
    }

    internal IReadOnlyList<int> GetAnnotationObjectNumbers(string subtypeName, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!PageDictionary.Items.TryGetValue("Annots", out var annotsObject)) {
            return Array.Empty<int>();
        }

        var annotations = ResolveArray(annotsObject);
        if (annotations is null) {
            return Array.Empty<int>();
        }
        EnsureAnnotationBudget(annotations);

        var result = new List<int>();
        foreach (var item in annotations.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (item is not PdfReference reference) {
                continue;
            }

            var annotation = ResolveDictionary(reference);
            if (annotation?.Get<PdfName>("Subtype")?.Name == subtypeName) {
                result.Add(reference.ObjectNumber);
            }
        }

        return result.Count == 0 ? Array.Empty<int>() : result.AsReadOnly();
    }

    private void EnsureAnnotationBudget(PdfArray annotations) {
        if (annotations.Items.Count > _limits.MaxAnnotationsPerPage) {
            throw PdfReadLimit.Exceeded(
                nameof(_limits.MaxAnnotationsPerPage),
                _limits.MaxAnnotationsPerPage,
                annotations.Items.Count);
        }
    }

    /// <summary>Extracts image XObjects referenced by this page.</summary>
    public IReadOnlyList<PdfExtractedImage> GetImages() {
        _demandContentExtraction?.Invoke("image");
        return GetImages(0);
    }

    internal IReadOnlyList<PdfExtractedImage> GetImages(int pageNumber) {
        return GetImages(pageNumber, GetImagePlacements(pageNumber));
    }

    internal void VisitImages(int pageNumber, Action<PdfExtractedImage> emit, CancellationToken cancellationToken) {
        Guard.NotNull(emit, nameof(emit));
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<PdfImagePlacement> placements = GetImagePlacements(pageNumber,
            includeHiddenOptionalContent: false,
            cancellationCheck: cancellationToken.ThrowIfCancellationRequested,
            cancellationToken: cancellationToken);
        VisitImagesForResources(ResolveDictionary(GetInheritedValue("Resources")), pageNumber, placements,
            colorizeImageMasks: false, new PageContentBudget(this, cancellationToken), emit,
            indexedSoftMaskMemo: null, deferredPayloads: null, cancellationToken);
    }

    internal IReadOnlyList<PdfExtractedImage> GetImages(int pageNumber, IReadOnlyList<PdfImagePlacement>? imagePlacements) {
        return GetImages(pageNumber, imagePlacements, colorizeImageMasks: false);
    }

    internal IReadOnlyList<PdfExtractedImage> GetImages(int pageNumber,
        IReadOnlyList<PdfImagePlacement>? imagePlacements, PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo,
        CancellationToken cancellationToken) {
        PrepareOutputIntentRendering(cancellationToken);
        // The reading model hands images out with their payloads built on first use, so reading a page does not hold
        // a normalized copy of every image it places.
        var deferredPayloads = new PdfDeferredImagePayloads(() => {
            var budget = new PageContentBudget(this, CancellationToken.None);
            return new PdfDeferredImagePayloads.Budget(budget.TryConsumeColorFunctionEvaluations, budget.ColorFunctionResolutionContext);
        });
        var images = new List<PdfExtractedImage>();
        VisitImagesForResources(ResolveDictionary(GetInheritedValue("Resources")), pageNumber, imagePlacements,
            colorizeImageMasks: false, pageContentBudget: null, images.Add, indexedSoftMaskMemo, deferredPayloads, cancellationToken);
        return images.Count == 0 ? Array.Empty<PdfExtractedImage>() : images.AsReadOnly();
    }

    internal IReadOnlyList<PdfExtractedImage> GetImages(int pageNumber, IReadOnlyList<PdfImagePlacement>? imagePlacements, bool colorizeImageMasks) {
        return GetImages(pageNumber, imagePlacements, colorizeImageMasks, new PageContentBudget(this));
    }

    private IReadOnlyList<PdfExtractedImage> GetImages(
        int pageNumber,
        IReadOnlyList<PdfImagePlacement>? imagePlacements,
        bool colorizeImageMasks,
        PageContentBudget pageContentBudget,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo = null,
        CancellationToken cancellationToken = default) {
        return GetImagesForResources(
            ResolveDictionary(GetInheritedValue("Resources")),
            pageNumber,
            imagePlacements,
            colorizeImageMasks,
            pageContentBudget, indexedSoftMaskMemo, cancellationToken);
    }

    private IReadOnlyList<PdfExtractedImage> GetImagesForResources(
        PdfDictionary? resources,
        int pageNumber,
        IReadOnlyList<PdfImagePlacement>? imagePlacements,
        bool colorizeImageMasks = false,
        PageContentBudget? pageContentBudget = null,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo = null,
        CancellationToken cancellationToken = default) {
        var images = new List<PdfExtractedImage>();
        VisitImagesForResources(resources, pageNumber, imagePlacements, colorizeImageMasks,
            pageContentBudget, images.Add, indexedSoftMaskMemo, deferredPayloads: null, cancellationToken);
        return images.Count == 0 ? Array.Empty<PdfExtractedImage>() : images.AsReadOnly();
    }

    private void VisitImagesForResources(
        PdfDictionary? resources,
        int pageNumber,
        IReadOnlyList<PdfImagePlacement>? imagePlacements,
        bool colorizeImageMasks,
        PageContentBudget? pageContentBudget,
        Action<PdfExtractedImage> emit,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo,
        PdfDeferredImagePayloads? deferredPayloads,
        CancellationToken cancellationToken) {
        if (!cancellationToken.CanBeCanceled) cancellationToken = pageContentBudget?.CancellationToken ?? default;
        cancellationToken.ThrowIfCancellationRequested();
        if (resources != null) {
            ResourceResolver.VisitImageXObjectsForResources(
                resources,
                _objects,
                pageNumber,
                emit,
                imagePlacements,
                colorizeImageMasks,
                _limits,
                EffectiveOutputIntentColorTransform,
                pageContentBudget == null ? null : pageContentBudget.TryConsumeColorFunctionEvaluations,
                pageContentBudget?.ColorFunctionResolutionContext, indexedSoftMaskMemo, deferredPayloads, cancellationToken);
        }
        if (imagePlacements is not null) {
            for (int i = 0; i < imagePlacements.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfImagePlacement placement = imagePlacements[i];
                if (placement.InlineImageStream == null) {
                    continue;
                }

                emit(ResourceResolver.BuildExtractedImage(
                    pageNumber,
                    placement.ResourceName,
                    placement.ObjectNumber,
                    placement.DirectStreamIdentity,
                    placement.InlineImageStream,
                    _objects,
                    placement.ImageMaskColor,
                    placement.InlineImageResources ?? resources,
                    colorizeImageMasks,
                    _limits.MaxDecodedStreamBytes,
                    placement.RenderingIntent,
                    EffectiveOutputIntentColorTransform,
                    pageContentBudget == null ? null : pageContentBudget.TryConsumeColorFunctionEvaluations,
                    pageContentBudget?.ColorFunctionResolutionContext,
                    inheritedHasAuthoredRenderingIntent: placement.HasAuthoredRenderingIntent,
                    maxImageReferenceSteps: _limits.MaxImageReferenceSteps, deferredPayloads: deferredPayloads, cancellationToken: cancellationToken));
            }
        }
    }

    /// <summary>Extracts image XObject placement invocations from this page.</summary>
    public IReadOnlyList<PdfImagePlacement> GetImagePlacements() {
        _demandContentExtraction?.Invoke("image placement");
        return GetImagePlacements(0);
    }

    internal IReadOnlyList<PdfImagePlacement> GetImagePlacements(int pageNumber) {
        return GetImagePlacements(pageNumber, includeHiddenOptionalContent: false);
    }

    internal IReadOnlyList<PdfImagePlacement> GetImagePlacements(int pageNumber, CancellationToken cancellationToken) {
        PrepareOutputIntentRendering(cancellationToken);
        return GetImagePlacements(pageNumber, includeHiddenOptionalContent: false,
            cancellationCheck: cancellationToken.ThrowIfCancellationRequested,
            cancellationToken: cancellationToken);
    }

    internal IReadOnlyList<PdfImagePlacement> GetImagePlacements(
        int pageNumber,
        int maximumPlacements,
        string placementLimitName,
        Action<long> consumeWork,
        Action cancellationCheck) =>
        GetImagePlacementsBounded(pageNumber, maximumPlacements, placementLimitName, consumeWork, cancellationCheck,
            prepareOutputIntent: false, CancellationToken.None);

    internal IReadOnlyList<PdfImagePlacement> GetImagePlacements(
        int pageNumber,
        int maximumPlacements,
        string placementLimitName,
        Action<long> consumeWork,
        Action cancellationCheck,
        CancellationToken cancellationToken,
        bool prepareOutputIntent = true,
        bool readsText = false) =>
        GetImagePlacementsBounded(pageNumber, maximumPlacements, placementLimitName, consumeWork, cancellationCheck,
            prepareOutputIntent, cancellationToken, readsText);

    private IReadOnlyList<PdfImagePlacement> GetImagePlacementsBounded(
        int pageNumber, int maximumPlacements, string placementLimitName, Action<long> consumeWork, Action cancellationCheck,
        bool prepareOutputIntent, CancellationToken cancellationToken, bool readsText = false) {
#pragma warning disable CA1512 // ThrowIfNegative is unavailable on netstandard2.0 and net472.
        ArgumentOutOfRangeException.ThrowIfNegative(maximumPlacements);
#pragma warning restore CA1512
        Guard.NotNull(consumeWork, nameof(consumeWork));
        Guard.NotNull(cancellationCheck, nameof(cancellationCheck));
        if (prepareOutputIntent) PrepareOutputIntentRendering(cancellationToken);
        return GetImagePlacements(
            pageNumber,
            includeHiddenOptionalContent: false,
            maximumPlacements: maximumPlacements, placementLimitName: placementLimitName,
            consumeWork: consumeWork,
            cancellationCheck: cancellationCheck,
            readsText: readsText,
            cancellationToken: cancellationToken);
    }

    internal IReadOnlyList<PdfImagePlacement> GetImagePlacementsIncludingHiddenOptionalContent(int pageNumber) {
        IReadOnlyList<PdfImagePlacement> visible = GetImagePlacements(pageNumber, includeHiddenOptionalContent: false);
        IReadOnlyList<PdfImagePlacement> all = GetImagePlacements(pageNumber, includeHiddenOptionalContent: true);
        if (all.Count == visible.Count) return all;

        var visibleContentOrderKeys = new HashSet<PdfContentOrderKey>(visible
            .Select(static placement => placement.ContentOrderKey)
            .OfType<PdfContentOrderKey>());
        return all
            .Select(placement => placement.ContentOrderKey is not null && visibleContentOrderKeys.Contains(placement.ContentOrderKey)
                ? placement
                : placement.WithHiddenOptionalContent(true))
            .ToArray();
    }

    // readsText: the caller also reads the page's text, which interprets the same operators under the same limits.
    internal IReadOnlyList<PdfImagePlacement> GetImagePlacements(
        int pageNumber,
        bool includeHiddenOptionalContent,
        int maximumPlacements = int.MaxValue, string placementLimitName = "ImagePlacements",
        Action<long>? consumeWork = null,
        Action? cancellationCheck = null,
        bool readsText = false,
        CancellationToken cancellationToken = default) {
        cancellationCheck?.Invoke();
        var placements = new List<PdfImagePlacement>();
        var pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        var activeForms = new HashSet<PdfStream>();
        double pageHeight = GetPageSizeInPoints().Height;
        var pageContentBudget = new PageContentBudget(this, cancellationToken);

        // The placement parser reads the decoded bytes directly; only string-based passes need the Latin-1 copy.
        PdfContentSource content = GetContentStreamSequence(pageContentBudget).Source;
        cancellationCheck?.Invoke();
        if (content.Length > 0) {
            Action? operationCheck = consumeWork is null && cancellationCheck is null
                ? null
                : () => {
                    cancellationCheck?.Invoke();
                    consumeWork?.Invoke(1L);
                };
            // Most pages of a text document draw no object, and their bytes show that. The text pass then validates the
            // operators and records the invoked resources, so the content is not interpreted here as well.
            if (readsText && !content.MayHoldOperator("Do") && !content.MayHoldOperator("BI")) return Array.Empty<PdfImagePlacement>();
            PdfPageInvokedResourceNames invokedResources = GetRootInvokedResourceNames(
                content,
                pageResources,
                operationCheck);
            cancellationCheck?.Invoke();
            if (!invokedResources.HasObjectPaint &&
                !HasIndirectPaintResources(pageResources, operationCheck, cancellationToken)) {
                cancellationCheck?.Invoke();
                return Array.Empty<PdfImagePlacement>();
            }
            CollectImagePlacementsAndForms(
                content,
                pageResources,
                pageNumber,
                Matrix2D.Identity,
                pageHeight,
                placements,
                activeForms,
                includeHiddenOptionalContent: includeHiddenOptionalContent,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root,
                invokedResourceNames: invokedResources,
                maximumPlacements: maximumPlacements, placementLimitName: placementLimitName,
                consumeWork: consumeWork,
                cancellationCheck: cancellationCheck);
        }

        return placements.Count == 0 ? Array.Empty<PdfImagePlacement>() : placements.AsReadOnly();
    }

    private bool MayContainFormXObjects(PdfDictionary? resources) {
        if (resources is null || !resources.Items.TryGetValue("XObject", out var xObjectValue)) {
            return false;
        }

        var xObjects = ResolveDictionary(xObjectValue);
        if (xObjects is null) {
            return true;
        }

        foreach (var value in xObjects.Items.Values) {
            PdfStream? stream;
            if (value is PdfReference reference) {
                if (!PdfObjectLookup.TryGet(_objects, reference, out var indirectObject) ||
                    indirectObject.Value is not PdfStream referencedStream) {
                    return true;
                }

                stream = referencedStream;
            } else if (value is PdfStream directStream) {
                stream = directStream;
            } else {
                return true;
            }

            string? subtype = stream.Dictionary.Get<PdfName>("Subtype")?.Name;
            if (subtype is null || string.Equals(subtype, "Form", StringComparison.Ordinal)) {
                return true;
            }
        }

        return false;
    }

    private void CollectUnsupportedFormFilters(
        string content,
        PdfDictionary? resources,
        List<string> unsupported,
        StreamScan scan,
        PageContentBudget pageContentBudget,
        PdfTextClippingBudget textClippingBudget,
        int contentNestingDepth = 0) {
        EnsureContentNestingBudget(contentNestingDepth);
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var invocation in TextContentParser.ExtractFormInvocations(
                     content,
                     maxOperations: _limits.MaxContentOperations,
                     maxNestingDepth: _limits.MaxContentNestingDepth,
                     maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
                     maxOperands: _limits.MaxContentOperands,
                     textClippingBudget: textClippingBudget,
                     inlineImageComponentCount: name => GetDeclaredColorSpaceComponentCount(resources, name),
                     cancellationCheck: pageContentBudget.CancellationToken.ThrowIfCancellationRequested)) {
            pageContentBudget.CancellationToken.ThrowIfCancellationRequested();
            if (!names.Add(invocation.Name) || !TryGetFormStream(resources, invocation.Name, out var formStream)) {
                continue;
            }

            PdfDictionary? formResources = ResolveFormResources(formStream, resources);
            if (!scan.TryEnter(formStream, formResources)) {
                continue;
            }

            try {
                if (AddUnsupportedFilters(formStream, unsupported)) {
                    continue;
                }

                CollectUnsupportedFormFilters(PdfEncoding.Latin1GetString(pageContentBudget.Decode(formStream)), formResources, unsupported, scan, pageContentBudget, textClippingBudget, contentNestingDepth + 1);
            } catch (OfficeLimitExceededException exception) when (PdfReadLimit.IsCallStackExhaustion(exception) && pageContentBudget.SkipsFormsBeyondStack) {
                // A form nested deeper than this thread's stack allows is skipped; the rest of the content is kept.
                pageContentBudget.RecordRenderDegradation(PdfRenderCapabilities.FormNestingStackId, invocation.Name);
            } finally {
                scan.Leave();
            }
        }
    }

    private bool AddUnsupportedFilters(PdfStream stream, List<string> unsupported) {
        List<string> streamFilters = Filters.StreamDecoder.GetUnsupportedFilters(stream.Dictionary, _objects);
        foreach (string filterName in streamFilters) {
            if (!ContainsFilter(unsupported, filterName)) {
                unsupported.Add(filterName);
            }
        }

        return streamFilters.Count != 0;
    }

    // A non-embedded simple font is drawn with a substitute face by the glyph names its encoding and
    // Differences give; ToUnicode does not select what is painted. Symbolic fonts use built-in encodings
    // except where an explicit Difference replaces a code's glyph. The program checks come last: they can decode it.
    private static bool PaintsSubstitutedEncodingGlyphs(PdfFontResource font) {
        if (!font.HasToUnicode || !PaintsWithSubstituteFace(font)) return false;
        if (font.IsSymbolicSubstitute) return font.Differences is { Count: > 0 };
        return true;
    }

    private static bool PaintsWithSubstituteFace(PdfFontResource font) =>
        font.Type3 == null && !string.Equals(font.FontSubtype, "Type0", StringComparison.Ordinal) &&
        !font.HasDeferredDrawing && font.EmbeddedTrueTypeFont == null && font.DrawingFontFamily == null;

    private void CollectTextAndForms(
        PdfContentSource content,
        PdfDictionary? resources,
        Dictionary<string, Func<byte[], int, string>> decoders,
        Dictionary<string, Func<byte[], double>> widthProviders,
        Dictionary<string, PdfFontResource> fonts,
        List<PdfTextSpan> spans,
        HashSet<PdfStream> activeForms,
        double pageHeight,
        double paintOrderBase = 0D,
        double paintOrderScale = 1D,
        double paintOrderOffset = 0D,
        OfficeColor? initialFillColor = null,
        PdfPageColorSpace initialFillColorSpace = default,
        OfficeColor? initialStrokeColor = null,
        PdfPageColorSpace initialStrokeColorSpace = default,
        double? initialFillOpacity = null,
        double? initialStrokeOpacity = null,
        int initialTextRenderingMode = 0,
        PdfPageClipPath? initialClipPath = null,
        bool initialUnsupportedTextEffect = false,
        bool useLogicalTextFilters = true,
        bool includeArtifactText = false,
        int contentNestingDepth = 0,
        TextContentParser.TextOutputBudget? textOutputBudget = null,
        PdfTextClippingBudget? textClippingBudget = null,
        PageContentBudget? pageContentBudget = null,
        PdfContentOrderKey? contentOrderPrefix = null,
        int contentOrderOffset = 0,
        OfficeIccRenderingIntent initialRenderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfPaintColorSelection? initialFillColorSelection = null,
        PdfPaintColorSelection? initialStrokeColorSelection = null,
        int? contentStreamObjectNumber = null,
        Func<int, int?>? contentStreamObjectNumberAtOffset = null,
        bool inheritedArtifactContent = false,
        Action? cancellationCheck = null,
        bool includeHiddenOptionalContent = false,
        PdfTextStateSnapshot? initialTextState = null,
        Func<HashSet<string>>? visibleColorSpaceNames = null,
        Action<int>? onTextSpan = null,
        double initialStrokeWidth = 1D, int initialStrokeLineJoin = 0, double initialMiterLimit = 10D,
        bool initialFillColorResolved = true, bool initialStrokeColorResolved = true, string initialStrokeDashIdentity = "[]:0",
        TextContentParser.MarkedContentState? inheritedActualTextState = null,
        bool preserveGlyphText = false,
        bool ignoreActualText = false,
        bool requireMappedText = false,
        Action<TextContentParser.DrawingScope>? onCompletedDrawingScope = null,
        int initialStrokeLineCap = 0,
        Action<PdfUnsupportedTextMappingException, int?>? onUnmappableText = null,
        bool retainEditingEvidence = true,
        Action<string>? operatorVisitor = null,
        Action<double, string>? onArtifactText = null) {
        cancellationCheck?.Invoke();
        EnsureContentNestingBudget(contentNestingDepth);
        pageContentBudget ??= new PageContentBudget(this);
        textOutputBudget ??= new TextContentParser.TextOutputBudget(
            _limits.MaxActualTextCharacters,
            _limits.MaxDecodedTextCharacters);
        textClippingBudget ??= new PdfTextClippingBudget(_limits);
        Dictionary<string, Func<byte[], int, string>>? configuredDecoders = null;
        // Glyphs of one run are decoded and measured one at a time with the same font name instance,
        // so the last resolved decoder and width provider are reused instead of hashing the name again.
        string? lastDecoderFont = null;
        Func<byte[], int, string>? lastDecoder = null;
        bool lastDecoderFound = false;
        string? lastWidthFont = null;
        Func<byte[], double>? lastWidthProvider = null;
        bool lastWidthProviderFound = false;
        string? lastFontName = null;
        PdfFontResource? lastFont = null;
        bool lastFontFound = false;
        bool TryGetFont(string fontRes, out PdfFontResource font) {
            if (!ReferenceEquals(fontRes, lastFontName)) {
                lastFontFound = fonts.TryGetValue(fontRes, out lastFont);
                lastFontName = fontRes;
            }
            font = lastFont!;
            return lastFontFound;
        }
        string DecodeWithFontWithinLimit(string fontRes, byte[] bytes, int maximumCharacters) {
            try {
                if (!_preferToUnicode || !_useWinAnsiFallback) {
                    if (TryGetFont(fontRes, out PdfFontResource? resource)) {
                        configuredDecoders ??= new Dictionary<string, Func<byte[], int, string>>(StringComparer.Ordinal);
                        if (!configuredDecoders.TryGetValue(fontRes, out Func<byte[], int, string>? configured)) {
                            configured = ResourceResolver.CreateBudgetedDecoder(resource, _preferToUnicode, _useWinAnsiFallback);
                            configuredDecoders.Add(fontRes, configured);
                        }
                        return configured(bytes, maximumCharacters);
                    }
                    if (!_useWinAnsiFallback) throw new PdfUnsupportedTextMappingException(
                        new PdfFontResource(fontRes, string.Empty, "UnresolvedFont", false));
                }
                if (!ReferenceEquals(fontRes, lastDecoderFont)) {
                    lastDecoderFound = decoders.TryGetValue(fontRes, out lastDecoder);
                    lastDecoderFont = fontRes;
                }
                return lastDecoderFound
                    ? lastDecoder!(bytes, maximumCharacters)
                    : PdfWinAnsiEncoding.Decode(bytes, maximumCharacters);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf &&
                exception.LimitName == nameof(PdfReadLimits.MaxDecodedTextCharacters)
                && textOutputBudget.DecodedTextLimitName != nameof(PdfReadLimits.MaxDecodedTextCharacters)) {
                throw PdfReadLimit.Exceeded(textOutputBudget.DecodedTextLimitName,
                    textOutputBudget.MaxDecodedTextCharacters,
                    (long)textOutputBudget.MaxDecodedTextCharacters + 1L);
            }
        }
        string DecodeWithFont(string fontRes, byte[] bytes) =>
            DecodeWithFontWithinLimit(fontRes, bytes, _limits.MaxDecodedTextCharacters);
        double SumWidth1000(string fontRes, byte[] bytes) {
            if (!ReferenceEquals(fontRes, lastWidthFont)) {
                lastWidthProviderFound = widthProviders.TryGetValue(fontRes, out lastWidthProvider);
                lastWidthFont = fontRes;
            }
            return lastWidthProviderFound ? lastWidthProvider!(bytes) : (bytes?.Length ?? 0) * 500.0;
        }
        string? ResolveBaseFont(string fontRes) =>
            TryGetFont(fontRes, out PdfFontResource? font) ? font.BaseFont : null;
        bool IsType3FontResource(string fontRes) =>
            TryGetFont(fontRes, out PdfFontResource? font) &&
            string.Equals(font.FontSubtype, "Type3", StringComparison.Ordinal);
        PdfFontResource? ResolveTwoByteFont(string fontRes) =>
            TryGetFont(fontRes, out PdfFontResource? font) &&
            string.Equals(font.FontSubtype, "Type0", StringComparison.Ordinal) &&
            (font.Encoding is "Identity-H" or "Identity-V" || font.PredefinedCMap != null) ? font : null;
        bool IsSimpleFont(string fontRes) =>
            TryGetFont(fontRes, out PdfFontResource? font) && font.FontSubtype is "Type1" or "MMType1" or "TrueType" or "Type3";
        // Spans read the drawing family from the font when a caller asks for it, so plain text never hashes programs.
        PdfFontResource? ResolveDrawingFont(string fontRes) =>
            TryGetFont(fontRes, out PdfFontResource? font) ? font : null;
        Dictionary<string, Func<byte, string>>? substitutedGlyphDecoders = null;
        string? DecodeSubstitutedGlyph(string fontRes, byte[] code) {
            if (code.Length != 1 || !TryGetFont(fontRes, out PdfFontResource? font)) return null;
            if (PdfSymbolicFontEncoding.IsSymbolicEncoding(font.Encoding) && PaintsWithSubstituteFace(font)) {
                string? replacement = null;
                font.Differences?.TryGetValue(code[0], out replacement);
                if (PdfSymbolicFontEncoding.GetInstalledFaceCharacter(font.Encoding, code[0], replacement) is string character) return character;
            }
            if (!PaintsSubstitutedEncodingGlyphs(font)) return null;
            if (font.IsSymbolicSubstitute &&
                font.Differences?.ContainsKey(code[0]) != true) return null;
            substitutedGlyphDecoders ??= new Dictionary<string, Func<byte, string>>(StringComparer.Ordinal);
            if (!substitutedGlyphDecoders.TryGetValue(fontRes, out Func<byte, string>? decode)) {
                decode = ResourceResolver.CreateSimpleEncodingDecoder(font);
                substitutedGlyphDecoders.Add(fontRes, decode);
            }
            if (font.Differences?.TryGetValue(code[0], out string? glyphName) == true) {
                string? ligature = glyphName switch {
                    "ff" => "\uFB00", "fi" => "\uFB01", "fl" => "\uFB02",
                    "ffi" => "\uFB03", "ffl" => "\uFB04", _ => null
                };
                if (ligature != null) return ligature;
            }
            string text = decode(code[0]);
            return text.Length > 0 ? text : null;
        }
        // Null when the font has no program to look at.
        bool? IsEmptyPaintedGlyph(string fontRes, byte[] code) {
            if (!TryGetFont(fontRes, out PdfFontResource? resource) ||
                resource.DrawingProgram is not PdfDrawingFontProgram program || code.Length is < 1 or > 4) return null;
            int glyph = program.GlyphForCodeBytes(code);
            return program.IsEmptyGlyph(glyph);
        }
        int? ResolveFontWeight(string fontRes) =>
            TryGetFont(fontRes, out PdfFontResource? font) ? font.FontWeight : null;
        int? ResolveFontDescriptorFlags(string fontRes) =>
            TryGetFont(fontRes, out PdfFontResource? font) ? font.FontDescriptorFlags : null;
        byte[]? ResolveActualTextProperty(string propertyName) =>
            GetMarkedContentActualTextBytes(resources, propertyName);
        int? ResolveMarkedContentMcid(string propertyName) =>
            GetMarkedContentMcid(resources, propertyName);

        PdfPageOptionalContentVisibility? optionalContentVisibility = includeHiddenOptionalContent
            ? null
            : GetOptionalContentVisibility(resources);
        PageContentBudget colorSpaceBudget = pageContentBudget;
        IReadOnlyDictionary<string, PdfPageColorSpace> colorSpaceResources = GetDeferredColorSpaceResources(
            resources,
            visibleColorSpaceNames ?? (() => GetVisibleColorSpaceNames(
                content, resources, cancellationCheck ?? (Action)colorSpaceBudget.CancellationToken.ThrowIfCancellationRequested)),
            colorSpaceBudget);
        Dictionary<string, PdfPageGraphicsStateResource> graphicsStates =
            GetGraphicsStateResources(resources, pageContentBudget, decoders, widthProviders, fonts);
        // Plain text returns no colors, so it skips the whole-page scan that decides whether the output intent applies.
        PdfOutputIntentColorTransform? outputIntentColorTransform = spans is PdfTextSpan.PlainBuffer
            ? null
            : GetEffectiveOutputIntentColorTransform(pageContentBudget);
        // A missing Do token or no form XObject among the resources rules out forms. Otherwise the
        // form-invocation state machine shares the text pass's tokenizer instead of scanning the content a second time.
        TextContentParser.FormInvocationCollector? formInvocations = content.IndexOf("Do") < 0 || !HasFormXObject(resources)
            ? null
            : TextContentParser.CreateFormInvocationCollector(
                includeHiddenOptionalContent ? null : optionalContentVisibility,
                paintOrderBase,
                paintOrderScale,
                paintOrderOffset,
                graphicsStates,
                colorSpaceResources,
                pageHeight,
                initialFillColor,
                initialFillColorSpace,
                initialStrokeColor,
                initialStrokeColorSpace,
                initialFillOpacity,
                initialStrokeOpacity,
                initialTextRenderingMode,
                initialClipPath,
                initialUnsupportedTextEffect,
                mcidForProperty: ResolveMarkedContentMcid,
                maxOperations: _limits.MaxContentOperations,
                maxNestingDepth: _limits.MaxContentNestingDepth,
                maxOperands: _limits.MaxContentOperands,
                textClippingBudget: textClippingBudget,
                initialRenderingIntent: initialRenderingIntent,
                initialFillColorSelection: initialFillColorSelection,
                initialStrokeColorSelection: initialStrokeColorSelection,
                outputIntentColorTransform: outputIntentColorTransform,
                inlineImageComponentCount: name => GetDeclaredColorSpaceComponentCount(resources, name),
                inlineImageArrayComponentCount: array => GetDeclaredColorSpaceComponentCount(array),
                cancellationCheck: cancellationCheck,
                initialTextState: initialTextState,
                initialStrokeWidth: initialStrokeWidth, initialStrokeLineCap: initialStrokeLineCap, initialStrokeLineJoin: initialStrokeLineJoin, initialMiterLimit: initialMiterLimit,
                initialFillColorResolved: initialFillColorResolved, initialStrokeColorResolved: initialStrokeColorResolved, initialStrokeDashIdentity: initialStrokeDashIdentity);
        var actualTextForms = new Dictionary<int, TextContentParser.MarkedContentState>();
        // The parser adds straight to the caller's list unless ActualText state is shared with other content. That
        // state recognises its own stream's spans by list identity, so shared state keeps a separate list.
        bool parsesIntoSpans = inheritedActualTextState == null && onCompletedDrawingScope == null;
        int firstParsedSpan = spans.Count;
        List<PdfTextSpan> parsedSpans;
        try {
            parsedSpans = TextContentParser.Parse(
                content,
                DecodeWithFont,
                SumWidth1000,
                adjustKerningFromTJ: _adjustKerningFromTJ,
                actualTextForProperty: ResolveActualTextProperty,
                mcidForProperty: ResolveMarkedContentMcid,
                graphicsStates: graphicsStates,
                colorSpaces: colorSpaceResources,
                baseFontForResource: ResolveBaseFont,
                isType3FontResource: IsType3FontResource,
                drawingFontForResource: ResolveDrawingFont,
                isEmptyPaintedGlyphForResource: IsEmptyPaintedGlyph,
                visualEncodingForResource: DecodeSubstitutedGlyph,
                fontWeightForResource: ResolveFontWeight,
                fontDescriptorFlagsForResource: ResolveFontDescriptorFlags,
                optionalContentVisibility: includeHiddenOptionalContent ? null : optionalContentVisibility,
                pageHeight: pageHeight,
                paintOrderBase: paintOrderBase,
                paintOrderScale: paintOrderScale,
                paintOrderOffset: paintOrderOffset,
                initialFillColor: initialFillColor,
                initialFillColorSpace: initialFillColorSpace,
                initialStrokeColor: initialStrokeColor,
                initialStrokeColorSpace: initialStrokeColorSpace,
                initialFillOpacity: initialFillOpacity,
                initialStrokeOpacity: initialStrokeOpacity,
                initialTextRenderingMode: initialTextRenderingMode,
                initialClipPath: initialClipPath,
                useLogicalTextFilters: useLogicalTextFilters,
                preserveGlyphText: preserveGlyphText,
                ignoreActualText: ignoreActualText,
                requireMappedText: requireMappedText,
                onUnmappableText: onUnmappableText,
                onArtifactText: onArtifactText,
                includeArtifactText: includeArtifactText,
                maxOperations: _limits.MaxContentOperations,
                maxNestingDepth: _limits.MaxContentNestingDepth,
                maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
                isForm: name => TryGetFormStream(resources, name, out _),
                maxOperands: _limits.MaxContentOperands,
                maxActualTextCharacters: _limits.MaxActualTextCharacters,
                maxDecodedTextCharacters: _limits.MaxDecodedTextCharacters,
                textOutputBudget: textOutputBudget,
                textClippingBudget: textClippingBudget,
                decodeWithFontWithinLimit: DecodeWithFontWithinLimit,
                decodingEvidenceForResource: (fontName, bytes) => TryGetFont(fontName, out PdfFontResource? resource)
                    ? ResourceResolver.GetDecodingEvidence(resource, bytes, cancellationCheck, _preferToUnicode, _useWinAnsiFallback)
                    : new PdfTextDecodingEvidence(_useWinAnsiFallback ? PdfTextDecodingSource.WinAnsiFallback : PdfTextDecodingSource.Unmappable,
                        failureCode: PdfFontInspectionDiagnosticCode.MissingFontResource),
                contentOrderPrefix: contentOrderPrefix,
                contentOrderOffset: contentOrderOffset,
                initialUnsupportedEffect: initialUnsupportedTextEffect,
                initialRenderingIntent: initialRenderingIntent,
                initialFillColorSelection: initialFillColorSelection,
                initialStrokeColorSelection: initialStrokeColorSelection,
                outputIntentColorTransform: outputIntentColorTransform,
                inlineImageComponentCount: name => GetDeclaredColorSpaceComponentCount(resources, name),
                inlineImageArrayComponentCount: array => GetDeclaredColorSpaceComponentCount(array),
                contentStreamObjectNumber: contentStreamObjectNumber,
                contentStreamObjectNumberAtOffset: contentStreamObjectNumberAtOffset,
                initialArtifactContent: inheritedArtifactContent,
                cancellationCheck: cancellationCheck,
                initialTextState: initialTextState,
                onTextSpan: onTextSpan,
                initialStrokeWidth: initialStrokeWidth, initialStrokeLineCap: initialStrokeLineCap, initialStrokeLineJoin: initialStrokeLineJoin, initialMiterLimit: initialMiterLimit,
                initialFillColorResolved: initialFillColorResolved, initialStrokeColorResolved: initialStrokeColorResolved, initialStrokeDashIdentity: initialStrokeDashIdentity,
                inheritedActualTextState: inheritedActualTextState,
                onActualTextForm: (offset, state) => actualTextForms[offset] = state,
                onCompletedDrawingScope: onCompletedDrawingScope,
                twoByteFontForResource: ResolveTwoByteFont,
                isSimpleFontForResource: IsSimpleFont,
                retainEditingEvidence: retainEditingEvidence,
                formInvocations: formInvocations,
                operatorVisitor: operatorVisitor,
                output: parsesIntoSpans ? spans : null);
        } catch {
            if (parsesIntoSpans) spans.RemoveRange(firstParsedSpan, spans.Count - firstParsedSpan);
            throw;
        }
        if (!parsesIntoSpans) spans.AddRange(parsedSpans);

        if (formInvocations is null) return;

        foreach (var invocation in formInvocations.Invocations) {
            if (!TryGetFormStream(resources, invocation.Name, out int? formObjectNumber, out var formStream)) {
                continue;
            }

            if (!activeForms.Add(formStream)) {
                continue;
            }

            try {
                var formDict = formStream.Dictionary;
                if (!includeHiddenOptionalContent &&
                    optionalContentVisibility is not null &&
                    formDict.Items.TryGetValue("OC", out PdfObject? formOptionalContent) &&
                    optionalContentVisibility.IsHidden(formOptionalContent)) {
                    continue;
                }
                PdfDictionary? formResources = ResolveFormResources(formStream, resources);
                if (inheritedActualTextState is null && !actualTextForms.ContainsKey(invocation.SourceOperatorIndex) &&
                    IsRepeatedFormWithout(FormContents.Text, formStream, formResources, pageContentBudget)) {
                    if (pageContentBudget.DrawsEveryForm) pageContentBudget.DecodeForm(formStream, contentNestingDepth);
                    continue;
                }
                PdfFontResourceSet formFontResources = _fontResourceCache.GetOrCreate(formResources, _objects,
                    staysInDocument: spans is PdfTextSpan.PlainBuffer);
                var formDecoders = MergeDecoders(decoders, formFontResources.Decoders);
                var formWidths = MergeWidthProviders(widthProviders, formFontResources.WidthProviders);
                var formFonts = MergeFonts(fonts, formFontResources.Fonts);
                PdfTextStateSnapshot formInitialTextState = PreserveInheritedFormFontState(
                    invocation.TextState,
                    decoders,
                    widthProviders,
                    fonts,
                    formFontResources.Decoders,
                    formFontResources.WidthProviders,
                    formFontResources.Fonts,
                    formDecoders,
                    formWidths,
                    formFonts);
                var combinedTransform = ApplyFormMatrix(invocation.Transform, formDict);
                PdfContentSource formContent = WrapFormContentBytes(pageContentBudget.DecodeForm(formStream, contentNestingDepth), formDict, combinedTransform, out int formContentOffset);
                PdfContentOrderKey? formOrderPrefix = contentOrderPrefix?.Append(invocation.SourceOperatorIndex + contentOrderOffset);
                if (pageContentBudget.HasProjectedTransparencyGroup(formOrderPrefix)) continue;
                bool effectiveArtifactContent = inheritedArtifactContent || invocation.IsArtifactContent;
                TextContentParser.MarkedContentState? formActualTextState = inheritedActualTextState;
                if (actualTextForms.TryGetValue(invocation.SourceOperatorIndex, out var invocationActualText) &&
                    (formActualTextState == null || onCompletedDrawingScope != null))
                    formActualTextState = invocationActualText;

                CollectTextAndForms(
                    formContent,
                    formResources,
                    formDecoders,
                    formWidths,
                    formFonts,
                    spans,
                    activeForms,
                    pageHeight,
                    invocation.PaintOrder,
                    paintOrderScale * 0.000000001D,
                    -formContentOffset,
                    invocation.FillColor,
                    invocation.FillColorSpace,
                    invocation.StrokeColor,
                    invocation.StrokeColorSpace,
                    invocation.FillOpacity,
                    GetFormStrokeOpacity(formDict, invocation.FillOpacity, invocation.StrokeOpacity),
                    invocation.TextRenderingMode,
                    invocation.ClipPath,
                    invocation.HasUnsupportedEffect || HasTransparencyGroupForTextEditing(formDict),
                    useLogicalTextFilters,
                    includeArtifactText,
                    contentNestingDepth + 1,
                    textOutputBudget,
                    textClippingBudget,
                    pageContentBudget,
                    formOrderPrefix,
                    -formContentOffset,
                    invocation.RenderingIntent,
                    invocation.FillColorSelection,
                    invocation.StrokeColorSelection,
                    formObjectNumber,
                    contentStreamObjectNumberAtOffset: null,
                    inheritedArtifactContent: effectiveArtifactContent,
                    cancellationCheck: cancellationCheck,
                    includeHiddenOptionalContent: includeHiddenOptionalContent,
                    initialTextState: formInitialTextState,
                    onTextSpan: onTextSpan,
                    initialStrokeWidth: invocation.StrokeWidth, initialStrokeLineCap: invocation.StrokeLineCap, initialStrokeLineJoin: invocation.StrokeLineJoin, initialMiterLimit: invocation.MiterLimit,
                    initialFillColorResolved: invocation.FillColorResolved, initialStrokeColorResolved: invocation.StrokeColorResolved, initialStrokeDashIdentity: invocation.StrokeDashIdentity,
                    inheritedActualTextState: formActualTextState,
                    preserveGlyphText: preserveGlyphText,
                ignoreActualText: ignoreActualText,
                    requireMappedText: requireMappedText,
                    onUnmappableText: onUnmappableText,
                    onArtifactText: onArtifactText,
                    onCompletedDrawingScope: onCompletedDrawingScope,
                    retainEditingEvidence: retainEditingEvidence);
            } catch (OfficeLimitExceededException exception) when (PdfReadLimit.IsCallStackExhaustion(exception) && pageContentBudget.SkipsFormsBeyondStack) {
                // A form nested deeper than this thread's stack allows is skipped; the rest of the content is kept.
                pageContentBudget.RecordRenderDegradation(PdfRenderCapabilities.FormNestingStackId, invocation.Name);
            } finally {
                activeForms.Remove(formStream);
            }
        }
    }

    private void CollectImagePlacementsAndForms(
        PdfContentSource content,
        PdfDictionary? resources,
        int pageNumber,
        Matrix2D baseTransform,
        double pageHeight,
        List<PdfImagePlacement> placements,
        HashSet<PdfStream> activeForms,
        OfficeColor? initialFillColor = null,
        PdfPageColorSpace initialFillColorSpace = default,
        double? initialFillOpacity = null,
        double paintOrderBase = 0D,
        double paintOrderScale = 1D,
        double paintOrderOffset = 0D,
        PdfPageClipPath? initialClipPath = null,
        OfficeBlendMode initialBlendMode = OfficeBlendMode.Normal,
        OfficeBlendMode? initialAuthoredBlendMode = null,
        bool initialHasUnsupportedBlendMode = false,
        bool initialHasUnsupportedPaintState = false,
        bool initialHasUnsupportedImagePaintEffect = false,
        PdfPageImagePaintEffectState? initialImagePaintEffectState = null,
        bool initialHasSoftMask = false,
        bool initialHasAuthoredRenderingIntent = false,
        OfficeIccRenderingIntent initialRenderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfPaintColorSelection? initialFillColorSelection = null,
        PdfPaintColorSelection? initialStrokeColorSelection = null,
        int contentNestingDepth = 0,
        PdfTextClippingBudget? textClippingBudget = null,
        PageContentBudget? pageContentBudget = null,
        PdfContentOrderKey? contentOrderPrefix = null,
        bool skipTransparencyGroupForms = false,
        bool includeHiddenOptionalContent = false,
        int? contentStreamObjectNumber = null,
        int? inheritedMarkedContentId = null,
        int? inheritedMarkedContentStreamObjectNumber = null,
        bool inheritedArtifactContent = false,
        PdfPageInvokedResourceNames? invokedResourceNames = null,
        int maximumPlacements = int.MaxValue, string placementLimitName = "ImagePlacements",
        Action<long>? consumeWork = null,
        Action? cancellationCheck = null) {
        cancellationCheck?.Invoke();
        EnsureContentNestingBudget(contentNestingDepth);
        pageContentBudget ??= new PageContentBudget(this);
        textClippingBudget ??= new PdfTextClippingBudget(_limits);
        Action? operationCheck = consumeWork is null && cancellationCheck is null
            ? null
            : () => {
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1L);
            };
        PdfPageOptionalContentVisibility? optionalContentVisibility = includeHiddenOptionalContent
            ? null
            : GetOptionalContentVisibility(resources);
        PdfPageInvokedResourceNames invokedResources = invokedResourceNames ??
            GetInvokedResourceNames(content, resources, operationCheck);
        var graphicsStateResources = GetGraphicsStateResources(resources, pageContentBudget);
        var colorSpaceResources = GetColorSpaceResources(resources, invokedResources.ColorSpaces, pageContentBudget);
        // Placements come only from Do and inline images. Content without either has already been read
        // under the same limits by the invoked-resource analysis, so a second pass would find nothing.
        if (!invokedResources.HasObjectPaint) return;
        foreach (var invocation in PdfPageXObjectInvocationParser.Parse(
                     content,
                     baseTransform,
                     pageHeight,
                     graphicsStateResources,
                     colorSpaceResources,
                     optionalContentVisibility,
                     initialFillColor,
                     initialFillColorSpace,
                      initialFillOpacity,
                      paintOrderBase,
                      paintOrderScale,
                      paintOrderOffset,
                      initialClipPath,
                     maxOperations: _limits.MaxContentOperations,
                     maxNestingDepth: _limits.MaxContentNestingDepth,
                     isForm: name => TryGetFormStream(resources, name, out _),
                     maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
                     maxOperands: _limits.MaxContentOperands,
                     initialBlendMode: initialBlendMode,
                     initialAuthoredBlendMode: initialAuthoredBlendMode,
                     initialHasUnsupportedBlendMode: initialHasUnsupportedBlendMode,
                     initialHasUnsupportedPaintState: initialHasUnsupportedPaintState,
                     initialHasUnsupportedImagePaintEffect: initialHasUnsupportedImagePaintEffect,
                     initialImagePaintEffectState: initialImagePaintEffectState,
                     initialHasSoftMask: initialHasSoftMask,
                     initialHasAuthoredRenderingIntent: initialHasAuthoredRenderingIntent,
                     initialRenderingIntent: initialRenderingIntent,
                     initialFillColorSelection: initialFillColorSelection,
                     initialStrokeColorSelection: initialStrokeColorSelection,
                     outputIntentColorTransform: EffectiveOutputIntentColorTransform,
                     textClippingBudget: textClippingBudget,
                     inlineImageArrayComponentCount: array => GetDeclaredColorSpaceComponentCount(array),
                     mcidForProperty: propertyName => GetMarkedContentMcid(resources, propertyName),
                     operationCheck: operationCheck,
                     clipFontResolver: name => FindFontResource(resources, name))) {
            cancellationCheck?.Invoke();
            Matrix2D invocationTransform = invocation.Transform;
            PdfContentOrderKey? invocationOrder = contentOrderPrefix?.Append(invocation.SourceOperatorIndex);
            bool effectiveArtifactContent = inheritedArtifactContent || invocation.IsArtifactContent;
            int? effectiveMarkedContentId = effectiveArtifactContent
                ? null
                : invocation.MarkedContentId ?? inheritedMarkedContentId;
            int? effectiveMarkedContentStreamObjectNumber = !effectiveMarkedContentId.HasValue
                ? null
                : invocation.MarkedContentId.HasValue
                    ? contentStreamObjectNumber
                    : inheritedMarkedContentStreamObjectNumber;
            if (invocation.InlineImage != null) {
                PdfImagePlacement placement = BuildImagePlacement(
                    pageNumber,
                    invocation.InlineImage.ResourceName,
                    0,
                    invocation.InlineImage.DirectStreamIdentity,
                    invocationTransform,
                    invocation.ClipPath,
                    invocation.FillColor,
                    invocation.FillOpacity,
                    invocation.InlineImage.Stream,
                    resources,
                    invocation.PaintOrder,
                    fillPattern: pageContentBudget.ResolveImageMaskPattern(invocation.FillPattern, resources,
                        invocation.InlineImage.Stream.Dictionary, contentNestingDepth),
                    effectiveResources: resources,
                    authoredBlendMode: invocation.AuthoredBlendMode,
                    hasUnsupportedBlendMode: invocation.HasUnsupportedBlendMode,
                    hasUnsupportedPaintState: invocation.HasUnsupportedPaintState,
                    hasUnsupportedImagePaintEffect: invocation.HasUnsupportedImagePaintEffect,
                    hasSoftMask: invocation.HasSoftMask,
                    hasAuthoredRenderingIntent: invocation.HasAuthoredRenderingIntent,
                    renderingIntent: invocation.RenderingIntent,
                    objects: _objects,
                    markedContentId: effectiveMarkedContentId,
                    contentStreamObjectNumber: effectiveMarkedContentStreamObjectNumber,
                    userUnit: GetEffectiveUserUnit());
                AddPlacement(invocationOrder == null ? placement : placement.WithContentOrderKey(invocationOrder));
                continue;
            }

            if (TryGetImageXObject(
                    resources,
                    invocation.Name,
                    out int imageObjectNumber,
                    out int directStreamIdentity,
                    out PdfStream? imageStream)) {
                if (!includeHiddenOptionalContent &&
                    optionalContentVisibility is not null &&
                    imageStream!.Dictionary.Items.TryGetValue("OC", out PdfObject? imageOptionalContent) &&
                    optionalContentVisibility.IsHidden(imageOptionalContent)) {
                    continue;
                }
                PdfImagePlacement placement = BuildImagePlacement(
                    pageNumber,
                    invocation.Name,
                    imageObjectNumber,
                    directStreamIdentity,
                    invocationTransform,
                    invocation.ClipPath,
                    invocation.FillColor,
                    invocation.FillOpacity,
                    paintOrder: invocation.PaintOrder,
                    fillPattern: pageContentBudget.ResolveImageMaskPattern(invocation.FillPattern, resources,
                        imageStream!.Dictionary, contentNestingDepth),
                    effectiveResources: resources,
                    authoredBlendMode: invocation.AuthoredBlendMode,
                    hasUnsupportedBlendMode: invocation.HasUnsupportedBlendMode,
                    hasUnsupportedPaintState: invocation.HasUnsupportedPaintState,
                    hasUnsupportedImagePaintEffect: invocation.HasUnsupportedImagePaintEffect,
                    hasSoftMask: invocation.HasSoftMask,
                    hasAuthoredRenderingIntent: invocation.HasAuthoredRenderingIntent,
                    renderingIntent: invocation.RenderingIntent,
                    imageDictionary: imageStream!.Dictionary,
                    objects: _objects,
                    markedContentId: effectiveMarkedContentId,
                    contentStreamObjectNumber: effectiveMarkedContentStreamObjectNumber,
                    userUnit: GetEffectiveUserUnit());
                AddPlacement(invocationOrder == null ? placement : placement.WithContentOrderKey(invocationOrder));
                continue;
            }

            if (!TryGetFormStream(resources, invocation.Name, out int? formObjectNumber, out var formStream)) {
                continue;
            }

            if (pageContentBudget.HasProjectedTransparencyGroup(invocationOrder)) continue;
            if (skipTransparencyGroupForms &&
                (!TryClassifyType3TransparencyGroup(formStream.Dictionary, out bool isTransparencyGroup) || isTransparencyGroup)) {
                continue;
            }

            if (!activeForms.Add(formStream)) {
                continue;
            }

            try {
                var formDict = formStream.Dictionary;
                if (!includeHiddenOptionalContent &&
                    optionalContentVisibility is not null &&
                    formDict.Items.TryGetValue("OC", out PdfObject? formOptionalContent) &&
                    optionalContentVisibility.IsHidden(formOptionalContent)) {
                    continue;
                }
                PdfDictionary? formResources = ResolveFormResources(formStream, resources);
                if (IsRepeatedFormWithout(FormContents.Images, formStream, formResources, pageContentBudget)) continue;
                Matrix2D formTransform = ApplyFormMatrix(invocationTransform, formDict);
                cancellationCheck?.Invoke();
                PdfContentSource formContent = pageContentBudget.ReadForm(formStream, contentNestingDepth);
                cancellationCheck?.Invoke();
                CollectImagePlacementsAndForms(
                    formContent,
                    formResources,
                    pageNumber,
                    formTransform,
                    pageHeight,
                    placements,
                    activeForms,
                    invocation.FillColor,
                    invocation.FillColorSpace,
                    invocation.FillOpacity,
                    invocation.PaintOrder,
                    paintOrderScale * 0.000000001D,
                    initialClipPath: invocation.ClipPath,
                    initialBlendMode: invocation.BlendMode,
                    initialAuthoredBlendMode: invocation.AuthoredBlendMode,
                    initialHasUnsupportedBlendMode: invocation.HasUnsupportedBlendMode,
                    initialHasUnsupportedPaintState: invocation.HasUnsupportedPaintState,
                    initialHasUnsupportedImagePaintEffect: invocation.HasUnsupportedImagePaintEffect,
                    initialImagePaintEffectState: invocation.ImagePaintEffectState,
                    initialHasSoftMask: invocation.HasSoftMask,
                    initialHasAuthoredRenderingIntent: invocation.HasAuthoredRenderingIntent,
                    initialRenderingIntent: invocation.RenderingIntent,
                    initialFillColorSelection: invocation.FillColorSelection,
                    initialStrokeColorSelection: invocation.StrokeColorSelection,
                    contentNestingDepth: contentNestingDepth + 1,
                    textClippingBudget: textClippingBudget,
                    pageContentBudget: pageContentBudget,
                    contentOrderPrefix: invocationOrder,
                    skipTransparencyGroupForms: skipTransparencyGroupForms,
                    includeHiddenOptionalContent: includeHiddenOptionalContent,
                    contentStreamObjectNumber: formObjectNumber,
                    inheritedMarkedContentId: effectiveMarkedContentId,
                    inheritedMarkedContentStreamObjectNumber: effectiveMarkedContentStreamObjectNumber,
                    inheritedArtifactContent: effectiveArtifactContent,
                    invokedResourceNames: consumeWork is null ? pageContentBudget.GetFormResourceNames(formStream, formResources, formContent) : null,
                    maximumPlacements: maximumPlacements, placementLimitName: placementLimitName,
                    consumeWork: consumeWork,
                    cancellationCheck: cancellationCheck);
            } catch (OfficeLimitExceededException exception) when (PdfReadLimit.IsCallStackExhaustion(exception) && pageContentBudget.SkipsFormsBeyondStack) {
                // A form nested deeper than this thread's stack allows is skipped; the rest of the content is kept.
                pageContentBudget.RecordRenderDegradation(PdfRenderCapabilities.FormNestingStackId, invocation.Name);
            } finally {
                activeForms.Remove(formStream);
            }
        }

        void AddPlacement(PdfImagePlacement placement) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1L);
            if (placements.Count >= maximumPlacements) {
                throw PdfReadLimit.Exceeded(
                    placementLimitName,
                    maximumPlacements,
                    (long)placements.Count + 1L);
            }
            placements.Add(placement);
        }
    }

    private void EnsureContentNestingBudget(int contentNestingDepth) {
        if (contentNestingDepth > _limits.MaxContentNestingDepth) {
            throw PdfReadLimit.Exceeded(
                nameof(_limits.MaxContentNestingDepth),
                _limits.MaxContentNestingDepth,
                contentNestingDepth);
        }
        // Content nested deeper than the thread's stack allows stops with a typed rejection instead of overflowing it.
        // The form-invocation walkers catch it and skip only that nested form.
        if (!HasSufficientExecutionStack()) {
            throw PdfReadLimit.CallStackExhausted(_limits.MaxContentNestingDepth, contentNestingDepth);
        }
    }

    /// <summary>
    /// Whether a form the content draws, directly or through another form, marks an artifact. A form that cannot be
    /// read counts as one that may. Forms that are only declared are not decoded.
    /// </summary>
    private bool FormsMentionArtifacts(PdfContentSource content, PdfDictionary? resources, PageContentBudget budget) {
        // A form without its own resources looks names up in its caller's, so it is read once per caller.
        var visited = new HashSet<(PdfStream Form, PdfDictionary? Names)>();
        var pending = new Stack<(PdfContentSource Content, PdfDictionary? Resources)>();
        pending.Push((content, resources));
        while (pending.Count > 0) {
            (PdfContentSource current, PdfDictionary? names) = pending.Pop();
            if (current.IndexOf("Do") < 0 || !HasFormXObject(names)) continue;
            foreach (var invocation in TextContentParser.ExtractFormInvocations(
                current,
                maxOperations: _limits.MaxContentOperations,
                maxNestingDepth: _limits.MaxContentNestingDepth,
                maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
                maxOperands: _limits.MaxContentOperands,
                textClippingBudget: budget.AnalysisClippingBudget,
                inlineImageComponentCount: name => GetDeclaredColorSpaceComponentCount(names, name),
                cancellationCheck: budget.CancellationToken.ThrowIfCancellationRequested)) {
                if (!TryGetFormStream(names, invocation.Name, out PdfStream form)) continue;
                PdfDictionary? formNames = (form.Dictionary.Items.TryGetValue("Resources", out PdfObject? own) ? ResolveDictionary(own) : null) ?? names;
                if (!visited.Add((form, formNames))) continue;
                PdfContentSource formContent;
                try {
                    formContent = PdfEncoding.Latin1GetString(budget.Decode(form));
                } catch (Exception failure) when (failure is InvalidDataException or NotSupportedException) {
                    return true;
                }
                if (formContent.IndexOf("/Artifact") >= 0) return true;
                pending.Push((formContent, formNames));
            }
        }
        return false;
    }

    // Pages often name only image XObjects; their Do operators never invoke content to interpret.
    private bool HasFormXObject(PdfDictionary? resources) {
        if (resources is null || !resources.Items.TryGetValue("XObject", out var xoObj)) return false;
        var xoDict = ResolveDictionary(xoObj);
        if (xoDict is null) return false;
        foreach (string name in xoDict.Items.Keys) {
            if (TryGetFormStream(resources, name, out _, out _)) return true;
        }
        return false;
    }

    private bool TryGetFormStream(PdfDictionary? resources, string name, out PdfStream formStream) {
        return TryGetFormStream(resources, name, out _, out formStream);
    }

    private bool TryGetFormStream(PdfDictionary? resources, string name, out int? objectNumber, out PdfStream formStream) {
        objectNumber = null;
        if (resources is null || !resources.Items.TryGetValue("XObject", out var xoObj)) {
            formStream = null!;
            return false;
        }

        var xoDict = ResolveDictionary(xoObj);
        if (xoDict is null || !xoDict.Items.TryGetValue(name, out var formObj)) {
            formStream = null!;
            return false;
        }

        if (formObj is PdfReference formRef &&
            PdfObjectLookup.TryGet(_objects, formRef, out var indirectForm) &&
            indirectForm.Value is PdfStream stream &&
            string.Equals(stream.Dictionary.Get<PdfName>("Subtype")?.Name, "Form", StringComparison.Ordinal)) {
            objectNumber = formRef.ObjectNumber;
            formStream = stream;
            return true;
        }

        if (formObj is PdfStream directStream &&
            string.Equals(directStream.Dictionary.Get<PdfName>("Subtype")?.Name, "Form", StringComparison.Ordinal)) {
            formStream = directStream;
            return true;
        }

        formStream = null!;
        return false;
    }

    private bool TryGetImageXObject(PdfDictionary? resources, string name, out int objectNumber, out int directStreamIdentity) {
        return TryGetImageXObject(resources, name, out objectNumber, out directStreamIdentity, out _);
    }

    private bool TryGetXObjectStream(PdfDictionary? resources, string name, out PdfStream? stream) {
        stream = null;
        if (resources is null ||
            !resources.Items.TryGetValue("XObject", out PdfObject? xObjectsObject) ||
            ResolveDictionary(xObjectsObject) is not PdfDictionary xObjects ||
            !xObjects.Items.TryGetValue(name, out PdfObject? xObject)) return false;
        stream = ResolveObject(xObject) as PdfStream;
        return stream != null;
    }

    private bool TryGetImageXObject(PdfDictionary? resources, string name, out int objectNumber, out int directStreamIdentity, out PdfStream? imageStream) {
        objectNumber = 0;
        directStreamIdentity = 0;
        imageStream = null;
        if (resources is null || !resources.Items.TryGetValue("XObject", out var xoObj)) {
            return false;
        }

        var xoDict = ResolveDictionary(xoObj);
        if (xoDict is null || !xoDict.Items.TryGetValue(name, out var imageObj)) {
            return false;
        }

        PdfStream? stream = null;
        if (imageObj is PdfReference imageRef &&
            PdfObjectLookup.TryGet(_objects, imageRef, out var indirectImage) &&
            indirectImage.Value is PdfStream referencedStream) {
            objectNumber = imageRef.ObjectNumber;
            stream = referencedStream;
        } else if (imageObj is PdfStream directStream) {
            stream = directStream;
            directStreamIdentity = PdfDirectStreamIdentity.Compute(directStream);
        }

        bool isImage = stream is not null &&
            string.Equals(stream.Dictionary.Get<PdfName>("Subtype")?.Name, "Image", StringComparison.Ordinal);
        if (isImage) imageStream = stream;
        return isImage;
    }

    private static PdfImagePlacement BuildImagePlacement(
        int pageNumber,
        string resourceName,
        int objectNumber,
        int directStreamIdentity,
        Matrix2D transform,
        PdfPageClipPath? clipPath,
        OfficeColor imageMaskColor,
        double? imageOpacity,
        PdfStream? inlineImageStream = null,
        PdfDictionary? inlineImageResources = null,
        double paintOrder = 0D,
        PdfPagePatternSelection? fillPattern = null,
        PdfDictionary? effectiveResources = null,
        OfficeBlendMode? authoredBlendMode = null,
        bool hasUnsupportedBlendMode = false,
        bool hasUnsupportedPaintState = false,
        bool hasUnsupportedImagePaintEffect = false,
        bool hasSoftMask = false,
        bool hasAuthoredRenderingIntent = false,
        OfficeIccRenderingIntent renderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfDictionary? imageDictionary = null,
        Dictionary<int, PdfIndirectObject>? objects = null,
        int? markedContentId = null,
        int? contentStreamObjectNumber = null,
        double userUnit = 1D) {
        PdfDictionary? intentOwner = imageDictionary ?? inlineImageStream?.Dictionary;
        if (intentOwner is not null && objects is not null && PdfRenderingIntentResolver.TryRead(
                intentOwner,
                "Intent",
                objects,
                out OfficeIccRenderingIntent authoredImageIntent)) {
            hasAuthoredRenderingIntent = true;
            renderingIntent = authoredImageIntent;
        }
        var p0 = transform.Transform(0D, 0D);
        var p1 = transform.Transform(1D, 0D);
        var p2 = transform.Transform(0D, 1D);
        var p3 = transform.Transform(1D, 1D);
        double left = Math.Min(Math.Min(p0.X, p1.X), Math.Min(p2.X, p3.X));
        double right = Math.Max(Math.Max(p0.X, p1.X), Math.Max(p2.X, p3.X));
        double bottom = Math.Min(Math.Min(p0.Y, p1.Y), Math.Min(p2.Y, p3.Y));
        double top = Math.Max(Math.Max(p0.Y, p1.Y), Math.Max(p2.Y, p3.Y));

        return new PdfImagePlacement(
            pageNumber,
            resourceName,
            objectNumber,
            directStreamIdentity,
            transform.A,
            transform.B,
            transform.C,
            transform.D,
            transform.E,
            transform.F,
            left,
            bottom,
            Math.Max(0D, right - left),
            Math.Max(0D, top - bottom),
            clipPath,
            imageMaskColor,
            imageOpacity,
            inlineImageStream,
            inlineImageResources,
            paintOrder,
            fillPattern: fillPattern,
            effectiveResources: effectiveResources,
            blendMode: authoredBlendMode,
            hasUnsupportedBlendMode: hasUnsupportedBlendMode,
            hasUnsupportedPaintState: hasUnsupportedPaintState,
            hasUnsupportedImagePaintEffect: hasUnsupportedImagePaintEffect,
            hasSoftMask: hasSoftMask,
            hasAuthoredRenderingIntent: hasAuthoredRenderingIntent,
            renderingIntent: renderingIntent,
            markedContentId: markedContentId,
            contentStreamObjectNumber: contentStreamObjectNumber,
            effectiveDpiX: GetEffectiveImageDpi(intentOwner, "Width", transform.A, transform.B, userUnit, objects),
            effectiveDpiY: GetEffectiveImageDpi(intentOwner, "Height", transform.C, transform.D, userUnit, objects));
    }

    private static double? GetEffectiveImageDpi(PdfDictionary? image, string dimension, double x, double y, double userUnit,
        Dictionary<int, PdfIndirectObject>? objects) {
        if (image is null) return null;
        int pixels = ResourceResolver.ReadImageInteger(image, dimension, objects);
        if (pixels <= 0) return null;
        double scale = Math.Max(Math.Abs(x), Math.Abs(y));
        if (scale == 0D) return null;
        double normalizedX = x / scale;
        double normalizedY = y / scale;
        double dpi = pixels * 72D / Math.Sqrt(normalizedX * normalizedX + normalizedY * normalizedY) / scale / userUnit;
        return dpi > 0D && !double.IsInfinity(dpi) ? dpi : null;
    }

    private byte[]? GetMarkedContentActualTextBytes(PdfDictionary? resources, string propertyName) {
        if (resources is null ||
            !resources.Items.TryGetValue("Properties", out var propertiesObj)) {
            return null;
        }

        var properties = ResolveDictionary(propertiesObj);
        if (properties is null ||
            !properties.Items.TryGetValue(propertyName, out var propertyObj)) {
            return null;
        }

        var propertyDictionary = ResolveDictionary(propertyObj);
        if (propertyDictionary is null ||
            !propertyDictionary.Items.TryGetValue("ActualText", out var actualTextObj) ||
            ResolveObject(actualTextObj) is not PdfStringObj actualText) {
            return null;
        }

        return actualText.RawBytes;
    }

    private int? GetMarkedContentMcid(PdfDictionary? resources, string propertyName) {
        if (resources is null || !resources.Items.TryGetValue("Properties", out PdfObject? propertiesObject)) return null;
        PdfDictionary? properties = ResolveDictionary(propertiesObject);
        if (properties is null || !properties.Items.TryGetValue(propertyName, out PdfObject? propertyObject)) return null;
        PdfDictionary? property = ResolveDictionary(propertyObject);
        return property is null ? null : TryReadInteger(property, "MCID");
    }

    private PdfPageOptionalContentVisibility? GetOptionalContentVisibility(PdfDictionary? resources) =>
        PdfPageOptionalContentVisibility.Create(resources, _optionalContentVisibilityState);

    private static Dictionary<string, Func<byte[], int, string>> MergeDecoders(
        Dictionary<string, Func<byte[], int, string>> parent,
        Dictionary<string, Func<byte[], int, string>> local) {
        var merged = new Dictionary<string, Func<byte[], int, string>>(parent, StringComparer.Ordinal);
        foreach (var entry in local) {
            merged[entry.Key] = entry.Value;
        }

        return merged;
    }

    private static Dictionary<string, Func<byte[], string>> MergeDecoders(
        Dictionary<string, Func<byte[], string>> parent,
        Dictionary<string, Func<byte[], string>> local) {
        var merged = new Dictionary<string, Func<byte[], string>>(parent, StringComparer.Ordinal);
        foreach (var entry in local) {
            merged[entry.Key] = entry.Value;
        }

        return merged;
    }

    private static Dictionary<string, Func<byte[], double>> MergeWidthProviders(
        Dictionary<string, Func<byte[], double>> parent,
        Dictionary<string, Func<byte[], double>> local) {
        var merged = new Dictionary<string, Func<byte[], double>>(parent, StringComparer.Ordinal);
        foreach (var entry in local) {
            merged[entry.Key] = entry.Value;
        }

        return merged;
    }

    private static Dictionary<string, PdfFontResource> MergeFonts(
        Dictionary<string, PdfFontResource> parent,
        Dictionary<string, PdfFontResource> local) {
        var merged = new Dictionary<string, PdfFontResource>(parent, StringComparer.Ordinal);
        foreach (var entry in local) {
            merged[entry.Key] = entry.Value;
        }

        return merged;
    }

    private static PdfTextStateSnapshot PreserveInheritedFormFontState(
        PdfTextStateSnapshot inheritedTextState,
        Dictionary<string, Func<byte[], int, string>> parentDecoders,
        Dictionary<string, Func<byte[], double>> parentWidthProviders,
        Dictionary<string, PdfFontResource> parentFonts,
        Dictionary<string, Func<byte[], int, string>> localDecoders,
        Dictionary<string, Func<byte[], double>> localWidthProviders,
        Dictionary<string, PdfFontResource> localFonts,
        Dictionary<string, Func<byte[], int, string>> formDecoders,
        Dictionary<string, Func<byte[], double>> formWidthProviders,
        Dictionary<string, PdfFontResource> formFonts) {
        string inheritedFont = inheritedTextState.FontResource;
        if (!localDecoders.ContainsKey(inheritedFont) &&
            !localWidthProviders.ContainsKey(inheritedFont) &&
            !localFonts.ContainsKey(inheritedFont)) {
            return inheritedTextState;
        }

        const string AliasPrefix = "__OfficeIMOInheritedFont";
        string alias = AliasPrefix;
        int suffix = 1;
        while (formDecoders.ContainsKey(alias) || formWidthProviders.ContainsKey(alias) || formFonts.ContainsKey(alias)) {
            alias = AliasPrefix + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
            suffix++;
        }
        if (parentDecoders.TryGetValue(inheritedFont, out Func<byte[], int, string>? decoder)) formDecoders[alias] = decoder;
        if (parentWidthProviders.TryGetValue(inheritedFont, out Func<byte[], double>? widthProvider)) formWidthProviders[alias] = widthProvider;
        if (parentFonts.TryGetValue(inheritedFont, out PdfFontResource? font)) formFonts[alias] = font;
        return inheritedTextState.WithFont(alias, inheritedTextState.FontSize);
    }

    private static string WrapContentWithTransform(string content, Matrix2D transform) => WrapContentWithTransform(content, transform, out _);

    private static string WrapContentWithTransform(string content, Matrix2D transform, out int contentOffset) {
        string prefix = FormatTransformPrefix(transform);
        contentOffset = prefix.Length;
        return prefix + content + " Q";
    }

    // The bytes of WrapContentWithTransform for decoded page content, without a Latin-1 copy of the page.
    private static PdfContentSource WrapContentBytesWithTransform(PdfContentSource content, Matrix2D transform, out int contentOffset) {
        string prefix = FormatTransformPrefix(transform);
        const string Suffix = " Q";
        contentOffset = prefix.Length;
        PdfContentSource source = PdfContentSource.FromWrappedBytes(prefix, content.Bytes!, content.Length, Suffix).WithWrapperDepth(content.WrapperDepth + 1);
        return content.OperationReplay is { } replay && IsFinite(transform.A) && IsFinite(transform.B) &&
            IsFinite(transform.C) && IsFinite(transform.D) && IsFinite(transform.E) && IsFinite(transform.F)
            ? source.WithOperationReplay(replay, prefix)
            : source;
    }

    private static string FormatTransformPrefix(Matrix2D transform) => string.Format(
        System.Globalization.CultureInfo.InvariantCulture,
        "q {0} {1} {2} {3} {4} {5} cm ",
        transform.A,
        transform.B,
        transform.C,
        transform.D,
        transform.E,
        transform.F);

    private string WrapFormContentWithBoundingBoxClip(string content, PdfDictionary? formDict) =>
        WrapFormForReading(content, formDict).Text!;

    private PdfContentSource WrapFormForReading(string content, PdfDictionary? formDict) {
        string? prefix = FormatBoundingBoxClipPrefix(formDict);
        return prefix is null ? content : ((PdfContentSource)(prefix + content + " Q")).WithWrapperDepth(1);
    }

    private PdfContentSource WrapFormBytes(byte[] content, PdfDictionary formDict) {
        string? prefix = FormatBoundingBoxClipPrefix(formDict);
        if (prefix is null) return PdfContentSource.FromBytes(content);
        const string Suffix = " Q";
        var wrapped = new byte[checked(prefix.Length + content.Length + Suffix.Length)];
        int offset = WriteLatin1(prefix, wrapped, 0);
        Buffer.BlockCopy(content, 0, wrapped, offset, content.Length);
        WriteLatin1(Suffix, wrapped, offset + content.Length);
        return PdfContentSource.FromBytes(wrapped).WithWrapperDepth(1);
    }

    private string? FormatBoundingBoxClipPrefix(PdfDictionary? formDict) {
        if (formDict is null ||
            !TryReadRectangle(formDict.Items.TryGetValue("BBox", out PdfObject? bboxObject) ? bboxObject : null,
                out (double X1, double Y1, double X2, double Y2) bbox, allowEmpty: true)) {
            return null;
        }

        // A box without an area clips everything away, as a clip with an empty path does.
        double width = bbox.X2 - bbox.X1;
        double height = bbox.Y2 - bbox.Y1;

        return string.Format(
            System.Globalization.CultureInfo.InvariantCulture,
            "q {0} {1} {2} {3} re W n ",
            bbox.X1,
            bbox.Y1,
            width,
            height);
    }

    /// <summary>
    /// Builds the bytes of <see cref="WrapContentWithTransform(string, Matrix2D, out int)"/> applied to
    /// <see cref="WrapFormContentWithBoundingBoxClip(string, PdfDictionary?)"/>, without Latin-1 strings
    /// of the form content. The prefixes are ASCII, so offsets match the string form.
    /// </summary>
    private PdfContentSource WrapFormContentBytes(byte[] content, PdfDictionary? formDict, Matrix2D transform, out int contentOffset) {
        string transformPrefix = FormatTransformPrefix(transform);
        string? clipPrefix = FormatBoundingBoxClipPrefix(formDict);
        const string Suffix = " Q";
        contentOffset = transformPrefix.Length;
        int length = checked(transformPrefix.Length + content.Length + Suffix.Length +
            (clipPrefix is null ? 0 : clipPrefix.Length + Suffix.Length));
        var wrapped = new byte[length];
        int offset = WriteLatin1(transformPrefix, wrapped, 0);
        if (clipPrefix is not null) offset = WriteLatin1(clipPrefix, wrapped, offset);
        Buffer.BlockCopy(content, 0, wrapped, offset, content.Length);
        offset += content.Length;
        if (clipPrefix is not null) offset = WriteLatin1(Suffix, wrapped, offset);
        WriteLatin1(Suffix, wrapped, offset);
        return PdfContentSource.FromBytes(wrapped).WithWrapperDepth(clipPrefix is null ? 1 : 2);
    }

    private static int WriteLatin1(string value, byte[] destination, int start) {
        for (int index = 0; index < value.Length; index++) destination[start + index] = (byte)value[index];
        return start + value.Length;
    }

    private Matrix2D ApplyFormMatrix(Matrix2D invocationTransform, PdfDictionary? formDict) {
        return TryReadFormMatrix(formDict, out Matrix2D formMatrix)
            ? Matrix2D.Multiply(invocationTransform, formMatrix)
            : invocationTransform;
    }

    private bool TryReadFormMatrix(PdfDictionary? formDict, out Matrix2D formMatrix) {
        formMatrix = Matrix2D.Identity;
        if (formDict is null || !formDict.Items.TryGetValue("Matrix", out PdfObject? matrixObject)) return true;
        PdfObject? resolvedMatrix = ResolveEffectObject(matrixObject);
        if (resolvedMatrix is PdfNull) return true;
        if (resolvedMatrix is not PdfArray array || array.Items.Count != 6) return false;
        var values = new double[6];
        for (int index = 0; index < values.Length; index++) {
            if (ResolveEffectObject(array.Items[index]) is not PdfNumber number ||
                double.IsNaN(number.Value) ||
                double.IsInfinity(number.Value)) return false;
            values[index] = number.Value;
        }
        formMatrix = new Matrix2D(values[0], values[1], values[2], values[3], values[4], values[5]);
        return true;
    }

    private PdfObject? GetInheritedValue(string key) {
        PdfDictionary? current = PageDictionary;
        int guard = 0;
        while (current is not null && guard++ < 100) {
            if (current.Items.TryGetValue(key, out var value)) {
                return value;
            }

            if (!current.Items.TryGetValue("Parent", out var parentObj) ||
                parentObj is not PdfReference parentRef ||
                !PdfObjectLookup.TryGet(_objects, parentRef, out var parentIndirect) ||
                parentIndirect.Value is not PdfDictionary parentDict) {
                break;
            }

            current = parentDict;
        }

        return null;
    }

    private PdfDictionary? ResolveDictionary(PdfObject? obj) {
        if (obj is PdfDictionary dictionary) {
            return dictionary;
        }

        if (obj is PdfReference reference &&
            PdfObjectLookup.TryGet(_objects, reference, out var indirect) &&
            indirect.Value is PdfDictionary referencedDictionary) {
            return referencedDictionary;
        }

        return null;
    }

    private PdfObject? ResolveObject(PdfObject? obj) {
        return PdfObjectLookup.Resolve(_objects, obj);
    }

    private bool HasTransparencyGroupForTextEditing(PdfDictionary formDictionary) {
        if (!formDictionary.Items.TryGetValue("Group", out PdfObject? groupObject) ||
            ResolveTextEditingObjectChain(groupObject) is not PdfDictionary group ||
            !group.Items.TryGetValue("S", out PdfObject? subtypeObject)) {
            return false;
        }
        return ResolveTextEditingObjectChain(subtypeObject) is PdfName subtype &&
            string.Equals(subtype.Name, "Transparency", StringComparison.Ordinal);
    }

    private PdfObject? ResolveTextEditingObjectChain(PdfObject? value) {
        var visited = new HashSet<(int ObjectNumber, int Generation)>();
        int maximumDepth = Math.Max(1, _limits.MaxObjectNestingDepth);
        for (int depth = 0; depth < maximumDepth && value is PdfReference reference; depth++) {
            if (!visited.Add((reference.ObjectNumber, reference.Generation)) ||
                !PdfObjectLookup.TryGet(_objects, reference, out PdfIndirectObject? indirect)) {
                return null;
            }
            value = indirect.Value;
        }
        return value is PdfReference ? null : value;
    }

    private PdfArray? ResolveArray(PdfObject? obj) {
        if (obj is PdfArray array) {
            return array;
        }

        if (obj is PdfReference reference &&
            PdfObjectLookup.TryGet(_objects, reference, out var indirect) &&
            indirect.Value is PdfArray referencedArray) {
            return referencedArray;
        }

        return null;
    }

    private bool TryGetString(PdfObject? obj, out string? value) {
        if (ResolveObject(obj) is PdfStringObj text) {
            value = text.Value;
            return true;
        }

        value = null;
        return false;
    }

    private bool TryGetDestinationName(PdfObject? obj, out string? value) {
        return TryGetNameOrString(obj, out value);
    }

    private bool TryGetNameOrString(PdfObject? obj, out string? value) {
        switch (ResolveObject(obj)) {
            case PdfStringObj text when !string.IsNullOrEmpty(text.Value):
                value = text.Value;
                return true;
            case PdfName name when !string.IsNullOrEmpty(name.Name):
                value = name.Name;
                return true;
            default:
                value = null;
                return false;
        }
    }

    private string? TryReadActionType(PdfObject? obj) {
        var action = ResolveDictionary(obj);
        string? actionType = action?.Get<PdfName>("S")?.Name;
        return string.IsNullOrEmpty(actionType) ? null : actionType;
    }

    private int? TryReadInteger(PdfObject? obj) {
        if (ResolveObject(obj) is PdfNumber number &&
            number.Value >= int.MinValue &&
            number.Value <= int.MaxValue &&
            Math.Abs(number.Value - Math.Truncate(number.Value)) < double.Epsilon) {
            return (int)number.Value;
        }

        return null;
    }

    private void ReadAnnotationAppearanceMetadata(
        PdfDictionary annotation,
        string subtype,
        out string? defaultAppearance,
        out string? defaultStyle,
        out string? richContents,
        out string? richContentsPlainText,
        out double? effectiveFontSize,
        out global::OfficeIMO.OfficeColor? effectiveTextColor,
        out OfficeAlignment? effectiveTextAlign,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        defaultAppearance = null;
        defaultStyle = null;
        richContents = null;
        richContentsPlainText = null;
        effectiveFontSize = null;
        effectiveTextColor = null;
        effectiveTextAlign = null;
        PdfObject? richContentsObject = annotation.Items.TryGetValue("RC", out PdfObject? richContentsEntry) ? ResolveObject(richContentsEntry) : null;
        if (richContentsObject is PdfStream richContentsStream) {
            cancellationToken.ThrowIfCancellationRequested();
            (richContents, richContentsPlainText) = _annotationStreams.ReadAnnotationRichText(_objects, richContentsStream, cancellationToken);
        } else {
            TryGetString(richContentsObject, out richContents);
            richContentsPlainText = PdfFreeTextStyleParser.ExtractPlainText(richContents, cancellationToken);
        }
        if (!string.Equals(subtype, "FreeText", StringComparison.Ordinal)) {
            return;
        }

        TryGetString(annotation.Items.TryGetValue("DA", out PdfObject? defaultAppearanceObject) ? defaultAppearanceObject : null, out defaultAppearance);
        TryGetString(annotation.Items.TryGetValue("DS", out PdfObject? defaultStyleObject) ? defaultStyleObject : null, out defaultStyle);
        PdfFreeTextDefaultStyle parsedDefaultStyle = PdfFreeTextStyleParser.ParseDefaultStyle(defaultStyle, cancellationToken);
        effectiveFontSize = PdfDefaultAppearanceParser.TryReadFontSize(defaultAppearance, out double defaultAppearanceFontSize, cancellationToken)
            ? defaultAppearanceFontSize
            : parsedDefaultStyle.FontSize;
        effectiveTextColor = PdfDefaultAppearanceParser.TryReadTextColor(defaultAppearance, out global::OfficeIMO.OfficeColor defaultAppearanceTextColor, cancellationToken)
            ? defaultAppearanceTextColor
            : parsedDefaultStyle.TextColor;
        effectiveTextAlign = TryReadFreeTextAlignment(annotation, parsedDefaultStyle.TextAlignment);
    }

    private OfficeAlignment? TryReadFreeTextAlignment(PdfDictionary annotation, OfficeAlignment? defaultAlignment) {
        int? alignment = TryReadInteger(annotation.Items.TryGetValue("Q", out PdfObject? alignmentObject) ? alignmentObject : null);
        if (!alignment.HasValue) {
            return defaultAlignment;
        }

        return alignment.Value == 1
            ? OfficeAlignment.Center
            : alignment.Value == 2
                ? OfficeAlignment.Right
                : OfficeAlignment.Left;
    }

    private IReadOnlyList<double> ReadNumberArray(PdfObject? obj, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfArray? array = ResolveArray(obj);
        if (array is null || array.Items.Count == 0) {
            return Array.Empty<double>();
        }

        var values = new List<double>();
        for (int i = 0; i < array.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(array.Items[i]) is PdfNumber number) {
                values.Add(number.Value);
            }
        }

        return values.Count == 0 ? Array.Empty<double>() : values.AsReadOnly();
    }

    private IReadOnlyList<PdfAnnotationAdditionalAction> ReadAdditionalActions(PdfObject? obj, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var additionalActions = ResolveDictionary(obj);
        if (additionalActions is null || additionalActions.Items.Count == 0) {
            return Array.Empty<PdfAnnotationAdditionalAction>();
        }

        var actions = new List<PdfAnnotationAdditionalAction>();
        foreach (var item in additionalActions.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrEmpty(item.Key)) {
                continue;
            }

            string? actionType = TryReadActionType(item.Value);
            if (!string.IsNullOrEmpty(actionType)) {
                actions.Add(new PdfAnnotationAdditionalAction(item.Key, actionType!));
            }
        }

        return actions.Count == 0 ? Array.Empty<PdfAnnotationAdditionalAction>() : actions.AsReadOnly();
    }

    private bool TryReadFileSpecification(PdfObject? obj, out string? file) {
        PdfObject? resolved = ResolveObject(obj);
        if (resolved is PdfStringObj text && !string.IsNullOrEmpty(text.Value)) {
            file = text.Value;
            return true;
        }

        if (resolved is PdfDictionary dictionary) {
            if (TryGetString(dictionary.Items.TryGetValue("UF", out var unicodeFileObject) ? unicodeFileObject : null, out string? unicodeFile) &&
                !string.IsNullOrEmpty(unicodeFile)) {
                file = unicodeFile;
                return true;
            }

            if (TryGetString(dictionary.Items.TryGetValue("F", out var fileObject) ? fileObject : null, out string? fallbackFile) &&
                !string.IsNullOrEmpty(fallbackFile)) {
                file = fallbackFile;
                return true;
            }
        }

        file = null;
        return false;
    }

    private bool TryReadRemoteDestination(
        PdfObject? obj,
        out string? destinationName,
        out int? destinationPageNumber,
        out double? destinationTop,
        out PdfOpenActionDestinationMode? destinationMode,
        out double? destinationLeft,
        out double? destinationBottom,
        out double? destinationRight) {
        if (TryGetDestinationName(obj, out destinationName)) {
            destinationPageNumber = null;
            destinationTop = null;
            destinationMode = null;
            destinationLeft = null;
            destinationBottom = null;
            destinationRight = null;
            return true;
        }

        destinationName = null;
        destinationPageNumber = null;
        destinationTop = null;
        destinationMode = null;
        destinationLeft = null;
        destinationBottom = null;
        destinationRight = null;

        PdfObject? resolved = ResolveObject(obj);
        if (resolved is PdfDictionary dictionary &&
            dictionary.Items.TryGetValue("D", out var explicitDestination)) {
            resolved = ResolveObject(explicitDestination);
        }

        if (resolved is not PdfArray destination || destination.Items.Count < 2) {
            return false;
        }

        if (ResolveObject(destination.Items[0]) is PdfNumber pageIndex &&
            pageIndex.Value >= 0 &&
            pageIndex.Value < int.MaxValue &&
            Math.Abs(pageIndex.Value - Math.Truncate(pageIndex.Value)) < double.Epsilon) {
            destinationPageNumber = (int)pageIndex.Value + 1;
        }

        ReadDestinationCoordinates(destination, out destinationTop, out destinationMode, out destinationLeft, out destinationBottom, out destinationRight);
        return destinationPageNumber.HasValue || destinationTop.HasValue || destinationMode.HasValue || destinationLeft.HasValue || destinationBottom.HasValue || destinationRight.HasValue;
    }

    private bool TryReadLinkDestination(
        PdfObject? obj,
        out string? destinationName,
        out int? destinationPageObjectNumber,
        out double? destinationTop,
        out PdfOpenActionDestinationMode? destinationMode,
        out double? destinationLeft,
        out double? destinationBottom,
        out double? destinationRight) {
        if (TryGetDestinationName(obj, out destinationName)) {
            destinationPageObjectNumber = null;
            destinationTop = null;
            destinationMode = null;
            destinationLeft = null;
            destinationBottom = null;
            destinationRight = null;
            return true;
        }

        destinationPageObjectNumber = null;
        destinationTop = null;
        destinationMode = null;
        destinationLeft = null;
        destinationBottom = null;
        destinationRight = null;

        PdfObject? resolved = ResolveObject(obj);
        if (resolved is PdfDictionary dictionary &&
            dictionary.Items.TryGetValue("D", out var explicitDestination)) {
            resolved = ResolveObject(explicitDestination);
        }

        if (resolved is not PdfArray destination || destination.Items.Count < 2) {
            return false;
        }

        if (destination.Items[0] is PdfReference pageReference) {
            destinationPageObjectNumber = pageReference.ObjectNumber;
        }

        ReadDestinationCoordinates(destination, out destinationTop, out destinationMode, out destinationLeft, out destinationBottom, out destinationRight);
        return destinationPageObjectNumber.HasValue || destinationTop.HasValue || destinationMode.HasValue || destinationLeft.HasValue || destinationBottom.HasValue || destinationRight.HasValue;
    }

    private void ReadDestinationCoordinates(
        PdfArray destination,
        out double? destinationTop,
        out PdfOpenActionDestinationMode? destinationMode,
        out double? destinationLeft,
        out double? destinationBottom,
        out double? destinationRight) {
        destinationTop = null;
        destinationMode = null;
        destinationLeft = null;
        destinationBottom = null;
        destinationRight = null;

        if (ResolveObject(destination.Items[1]) is PdfName fitName) {
            switch (fitName.Name) {
                case "XYZ":
                    destinationMode = PdfOpenActionDestinationMode.Xyz;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber xyzLeft) {
                        destinationLeft = xyzLeft.Value;
                    }

                    if (destination.Items.Count > 3 && ResolveObject(destination.Items[3]) is PdfNumber xyzTop) {
                        destinationTop = xyzTop.Value;
                    }

                    break;
                case "Fit":
                    destinationMode = PdfOpenActionDestinationMode.Fit;
                    break;
                case "FitH":
                    destinationMode = PdfOpenActionDestinationMode.FitHorizontal;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber fitTop) {
                        destinationTop = fitTop.Value;
                    }

                    break;
                case "FitV":
                    destinationMode = PdfOpenActionDestinationMode.FitVertical;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber fitLeft) {
                        destinationLeft = fitLeft.Value;
                    }

                    break;
                case "FitR":
                    destinationMode = PdfOpenActionDestinationMode.FitRectangle;
                    if (destination.Items.Count > 5) {
                        if (ResolveObject(destination.Items[2]) is PdfNumber left) {
                            destinationLeft = left.Value;
                        }

                        if (ResolveObject(destination.Items[3]) is PdfNumber bottom) {
                            destinationBottom = bottom.Value;
                        }

                        if (ResolveObject(destination.Items[4]) is PdfNumber right) {
                            destinationRight = right.Value;
                        }

                        if (ResolveObject(destination.Items[5]) is PdfNumber top) {
                            destinationTop = top.Value;
                        }
                    }

                    break;
                case "FitB":
                    destinationMode = PdfOpenActionDestinationMode.FitBoundingBox;
                    break;
                case "FitBH":
                    destinationMode = PdfOpenActionDestinationMode.FitBoundingBoxHorizontal;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber fitBoundingTop) {
                        destinationTop = fitBoundingTop.Value;
                    }

                    break;
                case "FitBV":
                    destinationMode = PdfOpenActionDestinationMode.FitBoundingBoxVertical;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber fitBoundingLeft) {
                        destinationLeft = fitBoundingLeft.Value;
                    }

                    break;
                default:
                    if (destination.Items.Count > 3 && ResolveObject(destination.Items[3]) is PdfNumber fallbackTop) {
                        destinationTop = fallbackTop.Value;
                    }

                    break;
            }
        }
    }

    private bool HasNormalAppearance(PdfDictionary annotation) {
        return TryGetNormalAppearanceStream(annotation, out _);
    }

    private bool TryReadRectangle(PdfObject? obj, out (double X1, double Y1, double X2, double Y2) rect, bool allowEmpty = false) {
        rect = default;
        var array = ResolveArray(obj);
        if (array is null || array.Items.Count < 4) {
            return false;
        }

        if (ResolveObject(array.Items[0]) is not PdfNumber x1 ||
            ResolveObject(array.Items[1]) is not PdfNumber y1 ||
            ResolveObject(array.Items[2]) is not PdfNumber x2 ||
            ResolveObject(array.Items[3]) is not PdfNumber y2) {
            return false;
        }

        double left = Math.Min(x1.Value, x2.Value);
        double right = Math.Max(x1.Value, x2.Value);
        double bottom = Math.Min(y1.Value, y2.Value);
        double top = Math.Max(y1.Value, y2.Value);
        if (double.IsNaN(left) || double.IsInfinity(left) ||
            double.IsNaN(right) || double.IsInfinity(right) ||
            double.IsNaN(bottom) || double.IsInfinity(bottom) ||
            double.IsNaN(top) || double.IsInfinity(top) ||
            !allowEmpty && (right <= left || top <= bottom)) {
            return false;
        }

        rect = (left, bottom, right, top);
        return true;
    }

    private bool TryParseBox(PdfObject? box, out (double Width, double Height) size) {
        var arr = ResolveArray(box);
        if (arr is not null &&
            arr.Items.Count >= 4 &&
            arr.Items[0] is PdfNumber llx &&
            arr.Items[1] is PdfNumber lly &&
            arr.Items[2] is PdfNumber urx &&
            arr.Items[3] is PdfNumber ury) {
            double width = urx.Value - llx.Value;
            double height = ury.Value - lly.Value;
            if (width > 0 && height > 0) {
                size = (width, height);
                return true;
            }
        }

        size = default;
        return false;
    }

    private static double GlyphWidthEmForBase(string baseFont) {
        if (string.IsNullOrEmpty(baseFont)) return 0.55;
        if (ContainsIgnoreCase(baseFont, "courier")) return 0.6;
        if (ContainsIgnoreCase(baseFont, "times")) return 0.5;
        if (ContainsIgnoreCase(baseFont, "helvetica")) return 0.55;
        return 0.55;
    }

    private static bool ContainsIgnoreCase(string source, string value) {
#if NET8_0_OR_GREATER
        return source.Contains(value, System.StringComparison.OrdinalIgnoreCase);
#else
        return source.IndexOf(value, System.StringComparison.OrdinalIgnoreCase) >= 0;
#endif
    }

    /// <summary>
    /// Returns decoded page content with stream arrays concatenated in PDF processing order.
    /// </summary>
    private string GetContentStreamContent(PageContentBudget? pageContentBudget = null) {
        return GetContentStreamSequence(pageContentBudget).Content;
    }

    private PageContentStreamSequence GetContentStreamSequence(PageContentBudget? pageContentBudget = null) {
        pageContentBudget ??= new PageContentBudget(this);
        // A fresh budget decodes the page streams first, so a sequence decoded under the same limits
        // can be charged to it instead of being inflated again.
        bool freshBudget = pageContentBudget.IsUnused;
        PageContentStreamSequence? reusable = freshBudget ? GetReusableContentSequence() : null;
        if (reusable is not null) {
            pageContentBudget.ChargeReusedDecodes(reusable.DecodedStreams);
            return reusable;
        }

        List<PageContentStreamEntry> streams = GetContentStreamObjects();
        var decodedStreams = new KeyValuePair<PdfStream, byte[]>[streams.Count];
        PageContentStreamSequence sequence;
        if (streams.Count == 1) {
            PageContentStreamEntry entry = streams[0];
            byte[] decoded = DecodePageContentStream(pageContentBudget, entry.Stream);
            decodedStreams[0] = new KeyValuePair<PdfStream, byte[]>(entry.Stream, decoded);
            sequence = new PageContentStreamSequence(decoded,
                new[] { new PageContentStreamOffset(0, entry.ObjectNumber) }, decodedStreams);
        } else {
            var entries = new PageContentStreamOffset[streams.Count];
            var segments = new byte[streams.Count][];
            int offset = 0;
            for (int index = 0; index < streams.Count; index++) {
                PageContentStreamEntry entry = streams[index];
                // ISO 32000-2 Table 31 separates content-array streams with whitespace. Keep
                // operator identities in the same logical sequence used by content mutation.
                if (index > 0) offset = checked(offset + 1);
                entries[index] = new PageContentStreamOffset(offset, entry.ObjectNumber);
                byte[] decoded = DecodePageContentStream(pageContentBudget, entry.Stream);
                decodedStreams[index] = new KeyValuePair<PdfStream, byte[]>(entry.Stream, decoded);
                segments[index] = decoded;
                offset = checked(offset + decoded.Length);
            }
            sequence = new PageContentStreamSequence(
                PdfEncoding.JoinSegments(segments, (byte)PdfContentStreamSequenceDecoder.Separator), entries, decodedStreams);
        }

        if (freshBudget && pageContentBudget.SkippedContentStreams == 0) OfferReusableContentSequence(sequence);
        return sequence;
    }

    // Plain text extraction in lenient mode leaves out a page content stream whose data or filter declaration is
    // damaged and keeps the page's other streams. Read limits still stop the read, and streams with a CCITTFax or JBIG2
    // filter, whose decoders can report exhausted resources as damaged data, still fail it.
    private byte[] DecodePageContentStream(PageContentBudget pageContentBudget, PdfStream stream) {
        if (!pageContentBudget.SkipsUndecodableContentStreams) return pageContentBudget.Decode(stream);
        try {
            return pageContentBudget.Decode(stream);
        } catch (InvalidDataException) when (Filters.StreamDecoder.CanSkipUndecodablePageContent(stream.Dictionary, _objects)) {
            pageContentBudget.CancellationToken.ThrowIfCancellationRequested();
            pageContentBudget.SkippedContentStreams++;
            return Array.Empty<byte>();
        }
    }

    /// <summary>
    /// Keeps the decoded page content while the returned scope is open, so the passes of one page
    /// stage decode it once. Each pass is still charged for the content it reads.
    /// </summary>
    internal DecodedContentReuseScope ReuseDecodedContent(bool shareOperations = false) {
        lock (DecodedContentReuseSync) {
            _decodedContentReuseDepth++;
            if (shareOperations) {
                _sharedOperationDepth++;
                _reusableContentSequence?.EnableOperationReuse();
            }
        }
        return new DecodedContentReuseScope(this, shareOperations);
    }

    private PageContentStreamSequence? GetReusableContentSequence() {
        lock (DecodedContentReuseSync) return _decodedContentReuseDepth > 0 ? _reusableContentSequence : null;
    }

    private void OfferReusableContentSequence(PageContentStreamSequence sequence) {
        lock (DecodedContentReuseSync) {
            if (_decodedContentReuseDepth > 0) {
                if (_sharedOperationDepth > 0) sequence.EnableOperationReuse();
                _reusableContentSequence ??= sequence;
            }
        }
    }

    private void EndDecodedContentReuse(bool shareOperations) {
        lock (DecodedContentReuseSync) {
            if (shareOperations) _sharedOperationDepth--;
            if (_decodedContentReuseDepth > 0 && --_decodedContentReuseDepth == 0) {
                _reusableContentSequence = null;
                _reusableWrappedContent = null;
            }
        }
    }

    /// <summary>
    /// Same text as <see cref="WrapContentWithTransform(string, Matrix2D, out int)"/>. While decoded content is
    /// reused, visual passes that wrap the same page content in the same transform share one copy.
    /// </summary>
    private PdfContentSource WrapReusedContentWithTransform(PdfContentSource content, Matrix2D transform, out int contentOffset) {
        object key = (object?)content.Text ?? content.Bytes!;
        lock (DecodedContentReuseSync) {
            if (_decodedContentReuseDepth > 0 && _reusableWrappedContent is { } reused &&
                ReferenceEquals(reused.Content, key) && SameBits(reused.Transform, transform)) {
                contentOffset = reused.Offset;
                return reused.Wrapped;
            }
        }
        PdfContentSource wrapped = content.Text is string text
            ? ((PdfContentSource)WrapContentWithTransform(text, transform, out contentOffset)).WithWrapperDepth(content.WrapperDepth + 1)
            : WrapContentBytesWithTransform(content, transform, out contentOffset);
        lock (DecodedContentReuseSync) {
            if (_decodedContentReuseDepth > 0) _reusableWrappedContent = (key, transform, contentOffset, wrapped);
        }
        return wrapped;

        static bool SameBits(Matrix2D left, Matrix2D right) =>
            BitConverter.DoubleToInt64Bits(left.A) == BitConverter.DoubleToInt64Bits(right.A) &&
            BitConverter.DoubleToInt64Bits(left.B) == BitConverter.DoubleToInt64Bits(right.B) &&
            BitConverter.DoubleToInt64Bits(left.C) == BitConverter.DoubleToInt64Bits(right.C) &&
            BitConverter.DoubleToInt64Bits(left.D) == BitConverter.DoubleToInt64Bits(right.D) &&
            BitConverter.DoubleToInt64Bits(left.E) == BitConverter.DoubleToInt64Bits(right.E) &&
            BitConverter.DoubleToInt64Bits(left.F) == BitConverter.DoubleToInt64Bits(right.F);
    }

    private (object Content, Matrix2D Transform, int Offset, PdfContentSource Wrapped)? _reusableWrappedContent;

    private object? _decodedContentReuseSync;
    private int _decodedContentReuseDepth;
    private int _sharedOperationDepth;
    private PageContentStreamSequence? _reusableContentSequence;

    private object DecodedContentReuseSync => LazyInitializer.EnsureInitialized(ref _decodedContentReuseSync)!;

    internal readonly struct DecodedContentReuseScope : IDisposable {
        private readonly PdfReadPage? _page;
        private readonly bool _sharesOperations;

        internal DecodedContentReuseScope(PdfReadPage page, bool shareOperations) {
            _page = page;
            _sharesOperations = shareOperations;
        }

        public void Dispose() => _page?.EndDecodedContentReuse(_sharesOperations);
    }

    private List<PageContentStreamEntry> GetContentStreamObjects() {
        var streams = new List<PageContentStreamEntry>();
        CollectContentStreamObjects(streams, objectNumbers: null, consumeWork: null);
        return streams;
    }

    /// <summary>Collects root content stream object numbers without reading their decoded bytes.</summary>
    internal HashSet<int> GetPageContentStreamObjectNumbers(Action<long> consumeWork) {
        var objectNumbers = new HashSet<int>();
        CollectContentStreamObjects(streams: null, objectNumbers, consumeWork);
        return objectNumbers;
    }

    private void CollectContentStreamObjects(
        List<PageContentStreamEntry>? streams,
        HashSet<int>? objectNumbers,
        Action<long>? consumeWork) {
        consumeWork?.Invoke(1);
        var contents = PageDictionary.Items.TryGetValue("Contents", out var obj) ? obj : null;
        if (TryResolvePageContentStream(contents, out PageContentStreamEntry stream)) {
            Add(stream);
            return;
        }

        PdfArray? contentArray = ResolveArray(contents);
        if (contentArray is null) return;
        foreach (PdfObject item in contentArray.Items) {
            consumeWork?.Invoke(1);
            if (TryResolvePageContentStream(item, out stream)) Add(stream);
        }

        void Add(PageContentStreamEntry entry) {
            streams?.Add(entry);
            if (objectNumbers is not null && entry.ObjectNumber is int objectNumber) {
                objectNumbers.Add(objectNumber);
            }
        }
    }

    private bool TryResolvePageContentStream(PdfObject? item, out PageContentStreamEntry entry) {
        if (item is PdfReference reference &&
            PdfObjectLookup.TryGet(_objects, reference, out var indirect) &&
            indirect.Value is PdfStream referencedStream) {
            entry = new PageContentStreamEntry(referencedStream, reference.ObjectNumber);
            return true;
        }
        if (item is PdfStream stream) {
            entry = new PageContentStreamEntry(stream, null);
            return true;
        }
        entry = default;
        return false;
    }

    internal bool IsPageContentStreamObjectNumber(int? objectNumber) {
        if (!objectNumber.HasValue) return true;
        // Same streams as GetContentStreamObjects, without building the list: this runs once per marked-content lookup.
        PdfObject? contents = PageDictionary.Items.TryGetValue("Contents", out PdfObject? value) ? value : null;
        if (TryResolvePageContentStream(contents, out PageContentStreamEntry single)) return single.ObjectNumber == objectNumber;
        PdfArray? contentArray = ResolveArray(contents);
        if (contentArray is null) return false;
        foreach (PdfObject item in contentArray.Items) {
            if (TryResolvePageContentStream(item, out PageContentStreamEntry stream) && stream.ObjectNumber == objectNumber) return true;
        }
        return false;
    }

    private readonly struct PageContentStreamEntry {
        internal PageContentStreamEntry(PdfStream stream, int? objectNumber) {
            Stream = stream;
            ObjectNumber = objectNumber;
        }

        internal PdfStream Stream { get; }
        internal int? ObjectNumber { get; }
    }

    private readonly struct PageContentStreamOffset {
        internal PageContentStreamOffset(int startOffset, int? objectNumber) {
            StartOffset = startOffset;
            ObjectNumber = objectNumber;
        }

        internal int StartOffset { get; }
        internal int? ObjectNumber { get; }
    }

    private sealed class PageContentStreamSequence {
        private readonly PageContentStreamOffset[] _offsets;

        private readonly byte[] _contentBytes;
        private string? _content;
        private PdfContentOperationReplay? _operationReplay;
        private bool _operationReuseInitialized;

        internal PageContentStreamSequence(byte[] contentBytes, PageContentStreamOffset[] offsets,
            KeyValuePair<PdfStream, byte[]>[] decodedStreams) {
            _contentBytes = contentBytes;
            _offsets = offsets;
            DecodedStreams = decodedStreams;
        }

        /// <summary>The decoded content bytes, read by the tokenizer without a string copy.</summary>
        internal PdfContentSource Source => Volatile.Read(ref _operationReplay) is { } replay
            ? PdfContentSource.FromBytes(_contentBytes).WithOperationReplay(replay)
            : PdfContentSource.FromBytes(_contentBytes);

        internal void EnableOperationReuse() {
            if (_operationReuseInitialized) return;
            _operationReuseInitialized = true;
            Volatile.Write(ref _operationReplay, PdfContentOperationReplay.Create(Source));
        }

        /// <summary>The same content as a Latin-1 string, built once for passes that still read strings.</summary>
        internal string Content => Volatile.Read(ref _content) ??
            Interlocked.CompareExchange(ref _content, PdfEncoding.Latin1GetString(_contentBytes), null) ??
            _content!;

        /// <summary>The page streams in processing order with their decoded bytes.</summary>
        internal KeyValuePair<PdfStream, byte[]>[] DecodedStreams { get; }

        internal int? GetObjectNumber(int operatorOffset) {
            int low = 0;
            int high = _offsets.Length - 1;
            int match = -1;
            while (low <= high) {
                int middle = low + ((high - low) / 2);
                if (_offsets[middle].StartOffset <= operatorOffset) {
                    match = middle;
                    low = middle + 1;
                } else {
                    high = middle - 1;
                }
            }
            return match >= 0 ? _offsets[match].ObjectNumber : null;
        }
    }

    private static bool ContainsFilter(List<string> filters, string filterName) {
        for (int i = 0; i < filters.Count; i++) {
            if (string.Equals(filters[i], filterName, StringComparison.Ordinal)) {
                return true;
            }
        }

        return false;
    }

    private byte[] DecodeIfNeeded(PdfStream s, int maxDecodedBytes, CancellationToken cancellationToken = default) {
        EnsureStreamDecodable(s);
        return Filters.StreamDecoder.DecodeRequired(s, _objects, maxDecodedBytes, cancellationToken);
    }

    private static void EnsureStreamDecodable(PdfStream s) {
        if (s.DecodingFailed) {
            throw new InvalidDataException(
                "PDF page content stream could not be decoded safely" +
                (string.IsNullOrWhiteSpace(s.DecodingError) ? "." : ": " + s.DecodingError));
        }
    }

    internal sealed partial class PageContentBudget {
        private readonly PdfReadPage _page;
        private Dictionary<PdfStream, byte[]>? _decodedStreams;
        private long _decodedBytes;
        private long _remainingColorFunctionEvaluationWork;
        private long _positionedTextCharacters;
        private long _positionedTextWorkCharacters;
        private long _positionedTextProjectionCharacters;
        private long _clippedTextFontCopyWork;
        private readonly Action<OfficeDrawing>? _configureDrawing;
        internal Dictionary<(string Family, OfficeFontStyle Style), PaintedGlyphMap> PaintedGlyphMaps { get; } = new();

        internal PageContentBudget(PdfReadPage page, CancellationToken cancellationToken = default)
            : this(page, null, cancellationToken) { }

        internal PageContentBudget(PdfReadPage page, Action<OfficeDrawing>? configureDrawing,
            CancellationToken cancellationToken) {
            CancellationToken = cancellationToken;
            _configureDrawing = configureDrawing;
            _page = page;
            _remainingColorFunctionEvaluationWork = Math.Max(1, page._limits.MaxContentOperations);
            ColorFunctionResolutionContext = new PdfColorFunctionResolutionContext(
                Math.Min(page._limits.MaxDecodedStreamBytes, page._limits.MaxPageContentBytes), cancellationToken);
        }

        internal CancellationToken CancellationToken { get; }
        internal PdfColorFunctionResolutionContext ColorFunctionResolutionContext { get; }

        // Analysis passes parse many nested streams; charging them to one budget keeps clipping work bounded per page.
        internal PdfTextClippingBudget AnalysisClippingBudget => _analysisClippingBudget ??= new PdfTextClippingBudget(_page._limits);
        private PdfTextClippingBudget? _analysisClippingBudget;

        // The render invocation owns both resource limits and its final text profile.
        // Nested forms and pattern tiles must configure it before measuring glyphs.
        internal void ConfigureDrawing(OfficeDrawing drawing) => _configureDrawing?.Invoke(drawing);

        internal bool TryConsumeColorFunctionEvaluation(int evaluationCost) =>
            TryConsumeColorFunctionEvaluations(evaluationCost, 1L);

        internal bool TryConsumeColorFunctionEvaluations(int evaluationCost, long evaluationCount) {
            if (evaluationCount < 0L) return false;
            long cost;
            try {
                cost = checked(Math.Max(1, evaluationCost) * evaluationCount);
            } catch (OverflowException) {
                return false;
            }
            if (cost > _remainingColorFunctionEvaluationWork) return false;
            _remainingColorFunctionEvaluationWork -= cost;
            return true;
        }

        internal void ChargePositionedTextCharacters(int count) {
            CancellationToken.ThrowIfCancellationRequested();
            _positionedTextCharacters += count;
            if (_positionedTextCharacters > _page._limits.MaxPositionedTextCharactersPerPage) {
                throw PdfReadLimit.Exceeded(nameof(_page._limits.MaxPositionedTextCharactersPerPage),
                    _page._limits.MaxPositionedTextCharactersPerPage, _positionedTextCharacters);
            }
        }

        internal void ChargePositionedTextWorkCharacters(int count) {
            CancellationToken.ThrowIfCancellationRequested();
            _positionedTextWorkCharacters += count;
            if (_positionedTextWorkCharacters > _page._limits.MaxPositionedTextWorkCharactersPerPage) {
                throw PdfReadLimit.Exceeded(nameof(_page._limits.MaxPositionedTextWorkCharactersPerPage),
                    _page._limits.MaxPositionedTextWorkCharactersPerPage, _positionedTextWorkCharacters);
            }
        }

        internal void ChargePositionedTextProjectionCharacters(int count) {
            CancellationToken.ThrowIfCancellationRequested();
            _positionedTextProjectionCharacters += count;
            if (_positionedTextProjectionCharacters > _page._limits.MaxPositionedTextProjectionCharactersPerPage) {
                throw PdfReadLimit.Exceeded(nameof(_page._limits.MaxPositionedTextProjectionCharactersPerPage),
                    _page._limits.MaxPositionedTextProjectionCharactersPerPage, _positionedTextProjectionCharacters);
            }
        }

        internal void ChargeClippedTextFontCopyWork(int faceCount) {
            CancellationToken.ThrowIfCancellationRequested();
            // A child AddRange scans its growing collection and the parent merge
            // scans its existing faces. Charge both before any wrappers are cloned.
            long work = 2L * faceCount * Math.Max(1, faceCount);
            _clippedTextFontCopyWork += work;
            if (_clippedTextFontCopyWork > _page._limits.MaxClippedTextFontCopyWorkPerPage) {
                throw PdfReadLimit.Exceeded(nameof(_page._limits.MaxClippedTextFontCopyWorkPerPage),
                    _page._limits.MaxClippedTextFontCopyWorkPerPage, _clippedTextFontCopyWork);
            }
        }

        /// <summary>
        /// Decodes a form that the content being read draws. Only draws from the page itself count by their length alone.
        /// </summary>
        internal byte[] DecodeForm(PdfStream form, int drawnAtDepth) => Decode(form, isNestedDraw: drawnAtDepth > 0 || ReadsContentApartFromPage);

        internal byte[] Decode(PdfStream stream) => Decode(stream, isNestedDraw: false);

        private byte[] Decode(PdfStream stream, bool isNestedDraw) {
            CancellationToken.ThrowIfCancellationRequested();
            if (_decodedStreams is not null && _decodedStreams.TryGetValue(stream, out byte[]? cached)) {
                Charge(isNestedDraw ? GetRepeatedNestedCharge(cached.LongLength) : cached.LongLength);
                CountRepeatedRead();
                return cached;
            }

            long remainingPageBytes = (long)_page._limits.MaxPageContentBytes - _decodedBytes;
            if (remainingPageBytes <= 0L) {
                throw PdfReadLimit.Exceeded(
                    nameof(_page._limits.MaxPageContentBytes),
                    _page._limits.MaxPageContentBytes,
                    (long)_page._limits.MaxPageContentBytes + 1L);
            }

            int streamDecodeLimit = (int)Math.Min(_page._maxDecodedStreamBytes, remainingPageBytes);
            byte[] decoded;
            try {
                decoded = _page.DecodeIfNeeded(stream, streamDecodeLimit, CancellationToken);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf &&
                exception.LimitName == nameof(PdfReadLimits.MaxDecodedStreamBytes) &&
                remainingPageBytes <= _page._maxDecodedStreamBytes) {
                throw PdfReadLimit.Exceeded(
                    nameof(_page._limits.MaxPageContentBytes),
                    _page._limits.MaxPageContentBytes,
                    (long)_page._limits.MaxPageContentBytes + 1L);
            }

            if (stream.IsType3Glyph) decoded = PdfType3GlyphContent.IgnoreShapeColors(decoded, _page._limits, CancellationToken);
            Charge(decoded.LongLength);
            (_decodedStreams ??= new Dictionary<PdfStream, byte[]>())[stream] = decoded;
            return decoded;
        }

        internal void Validate(PdfStream stream) {
            CancellationToken.ThrowIfCancellationRequested();
            EnsureStreamDecodable(stream);
            long remainingPageBytes = (long)_page._limits.MaxPageContentBytes - _decodedBytes;
            if (remainingPageBytes <= 0L) {
                throw PdfReadLimit.Exceeded(
                    nameof(_page._limits.MaxPageContentBytes),
                    _page._limits.MaxPageContentBytes,
                    (long)_page._limits.MaxPageContentBytes + 1L);
            }

            int streamDecodeLimit = (int)Math.Min(_page._maxDecodedStreamBytes, remainingPageBytes);
            int decodedLength;
            try {
                decodedLength = Filters.StreamDecoder.ValidateRequired(
                    stream,
                    _page._objects,
                    streamDecodeLimit,
                    CancellationToken);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf &&
                exception.LimitName == nameof(PdfReadLimits.MaxDecodedStreamBytes) &&
                remainingPageBytes <= _page._maxDecodedStreamBytes) {
                throw PdfReadLimit.Exceeded(
                    nameof(_page._limits.MaxPageContentBytes),
                    _page._limits.MaxPageContentBytes,
                    (long)_page._limits.MaxPageContentBytes + 1L);
            }
            Charge(decodedLength);
        }

        /// <summary>True until this budget decodes or validates a stream.</summary>
        internal bool IsUnused => _decodedBytes == 0L && _decodedStreams is null;

        /// <summary>
        /// Charges page streams that another pass decoded under the same fresh-budget limits, in the
        /// order and amounts <see cref="Decode(PdfStream)"/> would have charged them.
        /// </summary>
        internal void ChargeReusedDecodes(KeyValuePair<PdfStream, byte[]>[] decodedStreams) {
            for (int index = 0; index < decodedStreams.Length; index++) {
                CancellationToken.ThrowIfCancellationRequested();
                KeyValuePair<PdfStream, byte[]> decoded = decodedStreams[index];
                Charge(decoded.Value.LongLength);
                (_decodedStreams ??= new Dictionary<PdfStream, byte[]>())[decoded.Key] = decoded.Value;
            }
        }

        private void Charge(long decodedBytes) {
            _decodedBytes += decodedBytes;
            if (_decodedBytes > _page._limits.MaxPageContentBytes) {
                throw PdfReadLimit.Exceeded(
                    nameof(_page._limits.MaxPageContentBytes),
                    _page._limits.MaxPageContentBytes,
                    _decodedBytes);
            }
        }
    }
}
