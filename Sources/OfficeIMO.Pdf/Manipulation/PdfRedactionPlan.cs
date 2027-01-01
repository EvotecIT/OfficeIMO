namespace OfficeIMO.Pdf;

/// <summary>Preview of text, image placements, vectors, and annotations that intersect requested redaction areas.</summary>
public sealed partial class PdfRedactionPlan {
    internal PdfRedactionPlan(
        PdfDocumentPreflight preflight,
        IReadOnlyList<PdfRedactionArea> areas,
        IReadOnlyList<PdfRedactionMatch> matches,
        IReadOnlyList<PdfDiagnosticFinding> findings,
        IReadOnlyList<string>? searchCriteria,
        string sourceSha256,
        IReadOnlyList<string>? pageIdentities = null,
        IReadOnlyList<IReadOnlyList<PdfRedactionTextObjectScope>>? reviewedTextObjectScopes = null,
        bool searchMatchCase = true,
        System.Text.RegularExpressions.RegexOptions searchRegexOptions = System.Text.RegularExpressions.RegexOptions.CultureInvariant,
        TimeSpan? searchRegexTimeout = null,
        IReadOnlyCollection<int>? searchPageNumbers = null,
        IReadOnlyCollection<string>? alternateTextSections = null,
        IReadOnlyDictionary<int, Dictionary<string, int>>? alternateTextPlacements = null, PdfRedactionEntitySearch? entitySearch = null) {
        EntitySearch = entitySearch;
        Areas = Array.AsReadOnly(areas.ToArray());
        PdfRedactionSearchCriteria[] textCriteria = areas.Select(static area => area.SearchCriteria).OfType<PdfRedactionSearchCriteria>().Distinct().ToArray();
        bool suppressText = entitySearch != null || textCriteria.Any(static criterion => criterion.Entities != null);
        Preflight = suppressText ? preflight.WithoutDocumentContent() : preflight;
        Matches = Array.AsReadOnly(matches.Select(match => suppressText || match.Kind != PdfRedactionMatchKind.FormField && match.Text is string text && textCriteria.Any(criterion => criterion.Matches(text))
            ? match.WithText(null, suppressText) : match).ToArray());
        Findings = findings;
        RequestedSearchCriteria = Array.AsReadOnly(searchCriteria?.ToArray() ?? Array.Empty<string>());
        SearchCriteria = Array.AsReadOnly(RequestedSearchCriteria.Select(static criterion => criterion.Split(':')[0]).ToArray());
        SearchPageNumbers = searchPageNumbers?.ToArray() ?? Areas.Where(static area => area.SearchCriteria is not null)
            .SelectMany(static area => area.SearchCriteria!.PageNumbers).Distinct().ToArray();
        SourceSha256 = sourceSha256;
        PageIdentities = pageIdentities ?? Array.Empty<string>();
        ReviewedTextObjectScopes = reviewedTextObjectScopes ?? Array.Empty<IReadOnlyList<PdfRedactionTextObjectScope>>();
        AlternateTextSections = new HashSet<string>(alternateTextSections ?? Array.Empty<string>(), StringComparer.Ordinal);
        AlternateTextPlacements = alternateTextPlacements ?? new Dictionary<int, Dictionary<string, int>>();
        SearchMatchCase = searchMatchCase;
        SearchRegexOptions = searchRegexOptions;
        SearchRegexTimeout = searchRegexTimeout ?? TimeSpan.FromSeconds(2);
    }

    /// <summary>Preflight result used while creating the plan.</summary>
    public PdfDocumentPreflight Preflight { get; }

    /// <summary>Requested redaction areas.</summary>
    public IReadOnlyList<PdfRedactionArea> Areas { get; }

    /// <summary>Text blocks, image placements, and annotations intersecting the requested areas.</summary>
    public IReadOnlyList<PdfRedactionMatch> Matches { get; }

    /// <summary>Diagnostics and warnings for the plan.</summary>
    public IReadOnlyList<PdfDiagnosticFinding> Findings { get; }

    /// <summary>Kinds of criteria used to derive the areas. Searched values are kept private.</summary>
    public IReadOnlyList<string> SearchCriteria { get; }

    internal IReadOnlyList<string> RequestedSearchCriteria { get; }
    internal IReadOnlyCollection<int> SearchPageNumbers { get; }

    /// <summary>SHA-256 fingerprint of the exact PDF bytes inspected while creating this plan.</summary>
    public string SourceSha256 { get; }

    internal IReadOnlyList<string> PageIdentities { get; }

    internal IReadOnlyList<IReadOnlyList<PdfRedactionTextObjectScope>> ReviewedTextObjectScopes { get; }

    /// <summary>Form fields with a widget below an area. They lose their value wherever another widget still shows them.</summary>
    internal IReadOnlyCollection<string> ClearedFields { get; set; } = Array.Empty<string>();

    internal HashSet<string> AlternateTextSections { get; }

    /// <summary>Per page, how many painted sections each alternate-text value describes, keyed by value fingerprint.</summary>
    internal IReadOnlyDictionary<int, Dictionary<string, int>> AlternateTextPlacements { get; }

    internal bool SearchMatchCase { get; }

    internal PdfRedactionEntitySearch? EntitySearch { get; }
    internal System.Text.RegularExpressions.RegexOptions SearchRegexOptions { get; }

    internal TimeSpan SearchRegexTimeout { get; }

    /// <summary>True when the source was inspectable and the plan contains no blocking findings.</summary>
    public bool IsReviewable =>
        Preflight.CanReadLogicalObjects &&
        Findings.All(static finding => finding.Severity != OfficeDiagnosticSeverity.Error);

    /// <summary>True when the plan areas were derived from explicit search criteria.</summary>
    public bool IsSearchDriven => SearchCriteria.Count > 0;

    /// <summary>True when at least one match was found.</summary>
    public bool HasMatches => Matches.Count > 0;

    internal bool MatchesSource(byte[] pdf) =>
        string.Equals(SourceSha256, ComputeSourceSha256(pdf), StringComparison.Ordinal);

    internal static string ComputeSourceSha256(byte[] pdf) {
        Guard.NotNull(pdf, nameof(pdf));
#if NET6_0_OR_GREATER
        return Convert.ToBase64String(System.Security.Cryptography.SHA256.HashData(pdf));
#else
        using var sha256 = System.Security.Cryptography.SHA256.Create();
        return Convert.ToBase64String(sha256.ComputeHash(pdf));
#endif
    }

    internal static IReadOnlyList<string> CapturePageIdentities(
        PdfReadDocument document,
        IReadOnlyList<PdfRedactionArea> reviewedAreas) =>
        CapturePageIdentities(document, reviewedAreas, reviewedTextObjectScopes: null, includeInteractiveContent: true);

    /// <summary>Captures the page identities of a source document together with its reviewed text objects, reading each page once. <paramref name="primitivesByPage"/> receives the visual primitives of every page that has a reviewed area.</summary>
    internal static IReadOnlyList<string> CaptureReviewedPages(
        PdfReadDocument document,
        IReadOnlyList<PdfRedactionArea> reviewedAreas,
        IReadOnlyCollection<string> clearedFields,
        Dictionary<int, IReadOnlyList<PdfPageVisualPrimitive>> primitivesByPage,
        bool areaPagesOnly,
        bool readsEveryText,
        PdfRedactionReadPages? readPages,
        out IReadOnlyList<IReadOnlyList<PdfRedactionTextObjectScope>> reviewedTextObjectScopes,
        CancellationToken cancellationToken) {
        var captured = new IReadOnlyList<PdfRedactionTextObjectScope>[document.Pages.Count];
        string[] identities = CapturePageIdentities(document, reviewedAreas, reviewedTextObjectScopes: null, includeInteractiveContent: true,
            clearedFields, captured, primitivesByPage, areaPagesOnly, readsEveryText, readPages, cancellationToken);
        reviewedTextObjectScopes = captured;
        return areaPagesOnly ? Array.Empty<string>() : identities;
    }

    internal static IReadOnlyList<string> CapturePageIdentities(
        PdfReadDocument document,
        IReadOnlyList<PdfRedactionArea> reviewedAreas,
        IReadOnlyList<IReadOnlyList<PdfRedactionTextObjectScope>> reviewedTextObjectScopes,
        IReadOnlyCollection<string>? clearedFields = null,
        PdfRedactionReadPages? readPages = null) {
        Guard.NotNull(reviewedTextObjectScopes, nameof(reviewedTextObjectScopes));
        return CapturePageIdentities(document, reviewedAreas, reviewedTextObjectScopes, includeInteractiveContent: true, clearedFields, readPages: readPages);
    }

    // Used only between an already verified redaction and its sanitization rewrite. This compares
    // all page content, including the redacted areas, while the sanitizer separately checks its
    // authorized removals from annotations, actions, and document metadata.
    internal static IReadOnlyList<string> CapturePageContentIdentities(PdfReadDocument document) =>
        CapturePageIdentities(document, Array.Empty<PdfRedactionArea>(),
            Array.Empty<IReadOnlyList<PdfRedactionTextObjectScope>>(), includeInteractiveContent: false);

    // Without reviewed text objects the document is the reviewed source itself, so each page supplies its own.
    private static string[] CapturePageIdentities(
        PdfReadDocument document,
        IReadOnlyList<PdfRedactionArea> reviewedAreas,
        IReadOnlyList<IReadOnlyList<PdfRedactionTextObjectScope>>? reviewedTextObjectScopes,
        bool includeInteractiveContent, IReadOnlyCollection<string>? clearedFields = null,
        IReadOnlyList<PdfRedactionTextObjectScope>[]? capturedTextObjectScopes = null,
        Dictionary<int, IReadOnlyList<PdfPageVisualPrimitive>>? primitivesByPage = null,
        bool areaPagesOnly = false,
        bool readsEveryText = false,
        PdfRedactionReadPages? readPages = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(reviewedAreas, nameof(reviewedAreas));
        IReadOnlyDictionary<int, string> stablePageReferences = CreateStablePageReferenceLabels(document);
        var tilingSourceIdentities = new System.Collections.Concurrent.ConcurrentDictionary<PdfPageTilingPatternResource, string>();
        // A cleared field changes on every page its widgets reach, including pages with no area.
        var affectedFields = new HashSet<string>(reviewedAreas.Where(static area => area.SearchCriteria is not null)
            .SelectMany(static area => area.SearchCriteria!.AffectedFields).Concat(clearedFields ?? Array.Empty<string>()), StringComparer.Ordinal);
        HashSet<int> removedAnnotations = includeInteractiveContent ? FindRemovedAnnotations(document, reviewedAreas) : new HashSet<int>();
        Func<PdfDictionary, string, bool> includeEntry = CreateIdentityEntryFilter(document, reviewedAreas, removedAnnotations, out bool leavesOutMetadata);
        // Then the identity of a page without an area does not depend on this redaction.
        bool keepsOtherPages = includeInteractiveContent && affectedFields.Count == 0 && removedAnnotations.Count == 0 && !leavesOutMetadata;
        ILookup<int, PdfRedactionArea> areasByPage = reviewedAreas.ToLookup(static area => area.PageNumber);
        var capturedPrimitives = new IReadOnlyList<PdfPageVisualPrimitive>?[document.Pages.Count];
        string[] identities = PdfPageParallelReader.Read(document.Pages.Count,
            PdfPageParallelReader.ResolveDegree(document.ReadOptions.MaxDegreeOfParallelism, document.Pages.Count), CapturePage, cancellationToken);
        for (int i = 0; i < capturedPrimitives.Length; i++) {
            if (capturedPrimitives[i] is IReadOnlyList<PdfPageVisualPrimitive> pagePrimitives) primitivesByPage?.Add(i + 1, pagePrimitives);
        }
        return identities;

        string CapturePage(int i, CancellationToken cancellationToken) {
            if (areaPagesOnly && !areasByPage.Contains(i + 1)) {
                if (capturedTextObjectScopes is not null) capturedTextObjectScopes[i] = Array.Empty<PdfRedactionTextObjectScope>();
                // Text without a readable mapping blocks a redaction wherever it is.
                if (readsEveryText) ReadText(document, i, readPages);
                return string.Empty;
            }
            PdfReadPage page = document.Pages[i];
            bool wholePage = keepsOtherPages && readPages is not null && !areasByPage.Contains(i + 1) &&
                (reviewedTextObjectScopes is null || i >= reviewedTextObjectScopes.Count || reviewedTextObjectScopes[i].Count == 0) &&
                PdfRedactionApplier.FindUnpaintedFormsHoldingSearch(document.Objects, page.PageDictionary, reviewedAreas, document.ReadOptions.Limits).Count == 0;
            if (wholePage && readPages!.GetIdentity(i) is string known) {
                if (capturedTextObjectScopes is not null) capturedTextObjectScopes[i] = Array.Empty<PdfRedactionTextObjectScope>();
                return known;
            }
            using PdfReadPage.DecodedContentReuseScope contentReuse = page.ReuseDecodedContent(shareOperations: document.CatalogDictionary?.Items.ContainsKey("StructTreeRoot") != true);
            PdfPageGeometry geometry = page.GetGeometry();
            int pageNumber = i + 1;
            PdfRedactionArea[] pageAreas = areasByPage[pageNumber].ToArray();
            var identity = new System.Text.StringBuilder();
            IReadOnlyList<PdfPageDrawingEffectTransition> drawingEffects = page.GetIdentityGraphicsEffectTransitions(cancellationToken);
            identity.Append(string.Join("|", new[] {
                page.RotationDegrees.ToString(System.Globalization.CultureInfo.InvariantCulture),
                FormatPageBoxIdentity(geometry.MediaBox),
                FormatPageBoxIdentity(geometry.CropBox),
                geometry.UserUnit?.ToString("R", System.Globalization.CultureInfo.InvariantCulture) ?? "null"
            }));
            IReadOnlyList<PdfTextSpan> spans = GetIdentityTextSpans(page, pageAreas);
            IReadOnlyList<PdfPageVisualPrimitive> primitives = page.GetIdentityVisualPrimitives(cancellationToken);
            IReadOnlyList<PdfImagePlacement> placements = page.GetImagePlacements();
            if (pageAreas.Length > 0) capturedPrimitives[i] = primitives;
            // Only an area, or text reviewed below one, is looked up in the scopes of a page.
            bool reviewed = pageAreas.Length > 0 || reviewedTextObjectScopes is not null && i < reviewedTextObjectScopes.Count && reviewedTextObjectScopes[i].Count > 0;
            PdfRedactionTextObjectScope[] currentTextObjectScopes = reviewed
                ? CreateTextObjectScopes(page, spans, primitives, placements, pageAreas) : Array.Empty<PdfRedactionTextObjectScope>();
            IReadOnlyList<PdfRedactionTextObjectScope> pageReviewedTextObjectScopes =
                reviewedTextObjectScopes is null ? currentTextObjectScopes.Where(static scope => scope.HasReviewedIntersection).ToArray()
                : i < reviewedTextObjectScopes.Count ? reviewedTextObjectScopes[i]
                : Array.Empty<PdfRedactionTextObjectScope>();
            if (capturedTextObjectScopes is not null) capturedTextObjectScopes[i] = pageReviewedTextObjectScopes;
            HashSet<string> keptFonts = AppendUnredactedTextIdentity(identity, document, spans, pageAreas, pageReviewedTextObjectScopes, currentTextObjectScopes, drawingEffects, includeEntry);
            AppendUnredactedPathIdentity(identity, document, page, primitives, pageAreas, drawingEffects, tilingSourceIdentities, includeEntry);
            AppendUnredactedImageIdentity(identity, document, page, placements, pageNumber, pageAreas, drawingEffects, includeEntry);
            if (includeInteractiveContent) {
                AppendUnredactedAnnotationIdentity(identity, document, page, pageAreas, stablePageReferences, affectedFields, removedAnnotations, includeEntry);
                AppendUnredactedLinkIdentity(identity, page, pageAreas, removedAnnotations);
            }
            AppendPageRenderingResourceIdentity(identity, document, page, reviewedAreas, keptFonts, includeEntry);
            identity.Append("|C:OCProperties:");
            PdfRedactionImageIdentity.AppendObjectGraph(
                identity,
                document.CatalogDictionary?.Items.TryGetValue("OCProperties", out PdfObject? optionalContent) == true ? optionalContent : null,
                document.Objects, includeEntry);
            string hash = ComputeIdentityHash(identity);
            if (wholePage) readPages!.AddIdentity(i, document.Pages.Count, hash);
            return hash;
        }
    }

    // Text without a readable mapping throws.
    private static void ReadText(PdfReadDocument document, int pageIndex, PdfRedactionReadPages? readPages) {
        if (readPages?.HasReadableText(pageIndex) == true) return;
        _ = GetIdentityTextSpans(document.Pages[pageIndex], Array.Empty<PdfRedactionArea>());
        readPages?.AddReadableText(pageIndex, document.Pages.Count);
    }

    /// <summary>
    /// Reads what a residual check needs: the paths of the pages with areas, and the text of every page, because text
    /// without a readable mapping blocks the check wherever it is. The page identities are compared separately.
    /// </summary>
    internal static void CaptureResidualPages(
        PdfReadDocument document,
        IReadOnlyList<PdfRedactionArea> areas,
        Dictionary<int, IReadOnlyList<PdfPageVisualPrimitive>> primitivesByPage,
        PdfRedactionReadPages? readPages,
        CancellationToken cancellationToken) {
        ILookup<int, PdfRedactionArea> areasByPage = areas.ToLookup(static area => area.PageNumber);
        IReadOnlyList<PdfPageVisualPrimitive>?[] captured = PdfPageParallelReader.Read<IReadOnlyList<PdfPageVisualPrimitive>?>(document.Pages.Count,
            PdfPageParallelReader.ResolveDegree(document.ReadOptions.MaxDegreeOfParallelism, document.Pages.Count), (index, token) => {
                PdfReadPage page = document.Pages[index];
                PdfRedactionArea[] pageAreas = areasByPage[index + 1].ToArray();
                if (pageAreas.Length == 0) {
                    ReadText(document, index, readPages);
                    return null;
                }
                _ = GetIdentityTextSpans(page, pageAreas);
                return page.GetIdentityVisualPrimitives(token);
            }, cancellationToken);
        for (int index = 0; index < captured.Length; index++) {
            if (captured[index] is IReadOnlyList<PdfPageVisualPrimitive> primitives) primitivesByPage.Add(index + 1, primitives);
        }
    }

    private static Dictionary<int, string> CreateStablePageReferenceLabels(PdfReadDocument document) {
        var labels = new Dictionary<int, string>();
        for (int pageIndex = 0; pageIndex < document.Pages.Count; pageIndex++) {
            int pageNumber = pageIndex + 1;
            labels[document.Pages[pageIndex].ObjectNumber] = "page:" + pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
        return labels;
    }

    // Clearing a section's ActualText changes what a reader reports for the text left in it, not what the page paints.
    private static IReadOnlyList<PdfTextSpan> GetIdentityTextSpans(PdfReadPage page, IReadOnlyList<PdfRedactionArea> pageAreas) =>
        pageAreas.Any(static area => area.RequiresGlyphRewrite)
            ? page.GetGlyphTextSpans(includeHiddenOptionalContent: true, ignoreActualText: true)
            : page.GetTextSpansIncludingHiddenOptionalContent(requireMappedText: true, ignoreActualText: true);

    /// <summary>Returns the names of the fonts the text outside the areas uses.</summary>
    private static HashSet<string> AppendUnredactedTextIdentity(
        System.Text.StringBuilder identity,
        PdfReadDocument document,
        IReadOnlyList<PdfTextSpan> spans,
        IReadOnlyList<PdfRedactionArea> pageAreas,
        IReadOnlyList<PdfRedactionTextObjectScope> reviewedTextObjectScopes,
        PdfRedactionTextObjectScope[] currentTextObjectScopes,
        IReadOnlyList<PdfPageDrawingEffectTransition> drawingEffects, Func<PdfDictionary, string, bool>? includeEntry = null) {
        var keptFonts = new HashSet<string>(StringComparer.Ordinal);
        var ignoredTextObjectKeys = new HashSet<PdfContentOrderKey>();
        int[] matchedScopeIndices = MatchReviewedTextObjectScopes(reviewedTextObjectScopes, currentTextObjectScopes);
        for (int reviewedIndex = 0; reviewedIndex < reviewedTextObjectScopes.Count; reviewedIndex++) {
            PdfRedactionTextObjectScope reviewed = reviewedTextObjectScopes[reviewedIndex];
            int matchedIndex = matchedScopeIndices[reviewedIndex];
            if (matchedIndex >= 0) {
                ignoredTextObjectKeys.Add(currentTextObjectScopes[matchedIndex].Key);
            } else if (reviewed.RequiresExpectedSurvivors) {
                identity.Append("|MissingReviewedTextSurvivors:")
                    .Append(reviewedIndex.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
        }
        for (int i = 0; i < spans.Count; i++) {
            PdfTextSpan span = spans[i];
            PdfTextSpanBounds bounds = PdfTextSpanGeometry.GetRedactionBounds(span);
            if (span.TextObjectOrderKey != null && ignoredTextObjectKeys.Contains(span.TextObjectOrderKey) ||
                span.TextObjectOrderKey == null && IntersectsReviewedArea(pageAreas, bounds.Left, bounds.Bottom, bounds.Width, bounds.Height)) continue;
            keptFonts.Add(span.FontResource);
            identity.Append("|T:")
                .Append(span.Text.Length.ToString(System.Globalization.CultureInfo.InvariantCulture))
                .Append(':').Append(span.Text)
                .Append(':').AppendIdentityNumber(span.X)
                .Append(',').AppendIdentityNumber(span.Y)
                .Append(',').AppendIdentityNumber(span.Advance)
                .Append(',').AppendIdentityNumber(span.FontSize)
                .Append(',').AppendIdentityNumber(span.RotationDegrees)
                .Append(',').Append(span.IsVisible ? '1' : '0')
                .Append(',').Append(span.TextRenderingMode);
            if (span.TextToPageTransform.HasValue) {
                Matrix2D transform = span.TextToPageTransform.Value;
                identity.Append(":tm:").AppendIdentityNumber(transform.A)
                    .Append(',').AppendIdentityNumber(transform.B)
                    .Append(',').AppendIdentityNumber(transform.C)
                    .Append(',').AppendIdentityNumber(transform.D)
                    .Append(',').AppendIdentityNumber(transform.E)
                    .Append(',').AppendIdentityNumber(transform.F);
            }
            AppendIdentityString(identity, span.BaseFont ?? span.DrawingFontFamily ?? span.FontResource);
            AppendIdentityColor(identity, span.Color);
            AppendIdentityString(identity, span.VisualPaintIdentity);
            PdfRedactionImageIdentity.AppendClip(identity, span.ClipPath);
            AppendDrawingEffectIdentity(identity, document, PdfReadPage.ResolveDrawingEffect(drawingEffects, span.PaintOrder, contentOrderKey: span.ContentOrderKey), includeEntry);
        }
        return keptFonts;
    }

    internal static int[] MatchReviewedTextObjectScopes(
        IReadOnlyList<PdfRedactionTextObjectScope> reviewed,
        PdfRedactionTextObjectScope[] current) {
        var matchedCurrentScopes = new bool[current.Length];
        var result = new int[reviewed.Count];
        for (int index = 0; index < result.Length; index++) result[index] = -1;
        for (int reviewedIndex = 0; reviewedIndex < reviewed.Count; reviewedIndex++) {
            PdfRedactionTextObjectScope scope = reviewed[reviewedIndex];
            int matchedIndex = FindUnmatchedTextObjectScope(scope, current, matchedCurrentScopes, requireSameOwner: true);
            if (matchedIndex < 0) {
                matchedIndex = FindUnmatchedTextObjectScope(scope, current, matchedCurrentScopes, requireSameOwner: false);
            }
            if (matchedIndex < 0) continue;
            matchedCurrentScopes[matchedIndex] = true;
            result[reviewedIndex] = matchedIndex;
        }
        return result;
    }

    private static int FindUnmatchedTextObjectScope(
        PdfRedactionTextObjectScope reviewed,
        PdfRedactionTextObjectScope[] current,
        bool[] matched,
        bool requireSameOwner) {
        for (int index = 0; index < current.Length; index++) {
            if (matched[index] || requireSameOwner != reviewed.HasSameOwner(current[index])) continue;
            if (reviewed.Matches(current[index])) return index;
        }
        return -1;
    }

    private static PdfRedactionTextObjectScope[] CreateTextObjectScopes(
        PdfReadPage page,
        IReadOnlyList<PdfTextSpan> spans,
        IReadOnlyList<PdfPageVisualPrimitive> primitives,
        IReadOnlyList<PdfImagePlacement> placements,
        IReadOnlyList<PdfRedactionArea>? reviewedAreas = null) {
        bool IntersectsReviewedPath(PdfPageVisualPrimitive path) {
            if (reviewedAreas == null) return false;
            double strokePadding = path.HasStrokePaint ? Math.Max(0D, path.StrokeWidth) / 2D : 0D;
            PdfVisualBounds userBounds = page.TransformVisualBoundsToUser(
                path.X - strokePadding,
                path.Y - strokePadding,
                path.X + path.Width + strokePadding,
                path.Y + path.Height + strokePadding);
            return IntersectsReviewedUnderlay(
                reviewedAreas,
                userBounds.Left,
                userBounds.Top,
                userBounds.Width,
                userBounds.Height);
        }
        PdfPageVisualPrimitive[] paths = primitives
            .Where(path => !IntersectsReviewedPath(path))
            .ToArray();
        PdfImagePlacement[] retainedImages = placements
            .Where(placement => reviewedAreas == null ||
                !IntersectsReviewedArea(reviewedAreas, placement.X, placement.Y, placement.Width, placement.Height))
            .ToArray();
        IGrouping<PdfContentOrderKey, PdfTextSpan>[] textObjectGroups = spans
            .Where(static span => span.TextObjectOrderKey is not null)
            .GroupBy(static span => span.TextObjectOrderKey!)
            .ToArray();
        var reviewedTextObjectScopes = new Dictionary<PdfContentOrderKey, PdfRedactionTextObjectScope>();
        if (reviewedAreas != null) {
            foreach (IGrouping<PdfContentOrderKey, PdfTextSpan> group in textObjectGroups) {
                var scope = new PdfRedactionTextObjectScope(group.Key, group.ToArray(), reviewedAreas);
                reviewedTextObjectScopes[group.Key] = scope;
            }
        }
        PdfContentOrderKey[] pathOrderKeys = paths
            .Select(static path => path.ContentOrderKey)
            .OfType<PdfContentOrderKey>()
            .OrderBy(static key => key)
            .ToArray();
        double[] pathPaintsWithoutKeys = paths
            .Where(static path => path.ContentOrderKey == null)
            .Select(static path => path.PaintOrder)
            .OrderBy(static value => value)
            .ToArray();
        double[] allPathPaints = paths.Select(static path => path.PaintOrder).OrderBy(static value => value).ToArray();
        PdfContentOrderKey[] imageOrderKeys = retainedImages
            .Select(static image => image.ContentOrderKey)
            .OfType<PdfContentOrderKey>()
            .OrderBy(static key => key)
            .ToArray();
        double[] imagePaintsWithoutKeys = retainedImages
            .Where(static image => image.ContentOrderKey == null)
            .Select(static image => image.PaintOrder)
            .OrderBy(static value => value)
            .ToArray();
        double[] allImagePaints = retainedImages.Select(static image => image.PaintOrder).OrderBy(static value => value).ToArray();
        PdfTextSpan[] retainedTextSpans = spans
            .Where(IsRetainedTextPaint)
            .ToArray();
        PdfContentOrderKey[] textOrderKeys = retainedTextSpans
            .Select(static span => span.ContentOrderKey)
            .OfType<PdfContentOrderKey>()
            .Distinct()
            .OrderBy(static key => key)
            .ToArray();
        double[] textPaintsWithoutKeys = retainedTextSpans
            .Where(static span => span.ContentOrderKey == null)
            .Select(static span => span.PaintOrder)
            .Distinct()
            .OrderBy(static value => value)
            .ToArray();
        double[] allTextPaints = retainedTextSpans
            .Select(static span => span.PaintOrder)
            .Distinct()
            .OrderBy(static value => value)
            .ToArray();

        bool IsRetainedTextPaint(PdfTextSpan span) {
            if (reviewedAreas == null || span.TextObjectOrderKey is not PdfContentOrderKey key) return true;
            if (reviewedTextObjectScopes.TryGetValue(key, out PdfRedactionTextObjectScope? objectScope) &&
                objectScope.HasReviewedIntersection &&
                !objectScope.RequiresExpectedSurvivors) return false;
            var spanScope = new PdfRedactionTextObjectScope(key, new[] { span }, reviewedAreas);
            return !spanScope.HasReviewedIntersection || spanScope.RequiresExpectedSurvivors;
        }

        PdfRedactionPaintOrderContext ResolvePaintOrderContext(PdfTextSpan span) => new(
            CountPaintsBefore(pathOrderKeys, pathPaintsWithoutKeys, allPathPaints, span.ContentOrderKey, span.PaintOrder),
            CountPaintsBefore(imageOrderKeys, imagePaintsWithoutKeys, allImagePaints, span.ContentOrderKey, span.PaintOrder),
            CountPaintsBefore(textOrderKeys, textPaintsWithoutKeys, allTextPaints, span.ContentOrderKey, span.PaintOrder));

        return textObjectGroups
            .Select(group => new PdfRedactionTextObjectScope(
                group.Key,
                group.ToArray(),
                reviewedAreas,
                ResolvePaintOrderContext))
            .ToArray();

        static int CountPaintsBefore(
            PdfContentOrderKey[] sortedOrderKeys,
            double[] sortedPaintOrdersWithoutKeys,
            double[] allSortedPaintOrders,
            PdfContentOrderKey? orderKey,
            double paintOrder) {
            if (orderKey == null) return CountValuesBefore(allSortedPaintOrders, paintOrder);
            return CountKeysBefore(sortedOrderKeys, orderKey) + CountValuesBefore(sortedPaintOrdersWithoutKeys, paintOrder);
        }

        static int CountKeysBefore(PdfContentOrderKey[] sortedOrderKeys, PdfContentOrderKey orderKey) {
            int lower = 0;
            int upper = sortedOrderKeys.Length;
            while (lower < upper) {
                int middle = lower + (upper - lower) / 2;
                if (sortedOrderKeys[middle].CompareTo(orderKey) < 0) {
                    lower = middle + 1;
                } else {
                    upper = middle;
                }
            }
            return lower;
        }

        static int CountValuesBefore(double[] sortedPaintOrders, double paintOrder) {
            int lower = 0;
            int upper = sortedPaintOrders.Length;
            while (lower < upper) {
                int middle = lower + (upper - lower) / 2;
                if (sortedPaintOrders[middle] < paintOrder) {
                    lower = middle + 1;
                } else {
                    upper = middle;
                }
            }
            return lower;
        }
    }

    private static void AppendPageRenderingResourceIdentity(
        System.Text.StringBuilder identity,
        PdfReadDocument document,
        PdfReadPage page,
        IReadOnlyList<PdfRedactionArea> reviewedAreas, HashSet<string> keptFonts, Func<PdfDictionary, string, bool>? includeEntry = null) {
        PdfDictionary? current = page.PageDictionary;
        var visited = new HashSet<int>();
        while (current != null) {
            if (current.Items.TryGetValue("Resources", out PdfObject? resourcesObject) &&
                PdfObjectLookup.TryResolveReferenceChain(document.Objects, resourcesObject, out PdfObject? resolvedResources) &&
                resolvedResources is PdfDictionary resources) {
                identity.Append("|R:Font:");
                PdfRedactionImageIdentity.AppendObjectGraph(identity, FindIdentityFonts(document.Objects, resources, keptFonts), document.Objects, includeEntry);
                identity.Append("|R:ExtGState:");
                PdfRedactionImageIdentity.AppendObjectGraph(identity, FindIdentityStates(document.Objects, resources), document.Objects, includeEntry);
                identity.Append("|R:Properties:");
                PdfRedactionImageIdentity.AppendObjectGraph(identity, FindOptionalContentProperties(document.Objects, resources), document.Objects, includeEntry);
                AppendFormRenderingResourceIdentity(identity, document.Objects, resources,
                    PdfRedactionApplier.FindUnpaintedFormsHoldingSearch(document.Objects, page.PageDictionary, reviewedAreas, document.ReadOptions.Limits), keptFonts, includeEntry);
                break;
            }
            if (!current.Items.TryGetValue("Parent", out PdfObject? parentObject) ||
                parentObject is not PdfReference parent ||
                !visited.Add(parent.ObjectNumber) ||
                !PdfObjectLookup.TryGet(document.Objects, parent, out PdfIndirectObject? parentIndirect) ||
                parentIndirect.Value is not PdfDictionary parentDictionary) return;
            current = parentDictionary;
        }
    }

    /// <summary>The fonts of a resource dictionary, without the drawn ones that no kept text uses: redaction clears those.</summary>
    private static PdfObject? FindIdentityFonts(Dictionary<int, PdfIndirectObject> objects, PdfDictionary resources, HashSet<string> keptFonts) {
        if (!resources.Items.TryGetValue("Font", out PdfObject? value) || PdfObjectLookup.Resolve(objects, value) is not PdfDictionary fonts) return value;
        var kept = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> entry in fonts.Items) {
            if (keptFonts.Contains(entry.Key) || PdfObjectLookup.Resolve(objects, entry.Value) is not PdfDictionary font ||
                font.Get<PdfName>("Subtype")?.Name != "Type3" && !PdfRedactionApplier.IsClearedFont(font)) kept.Items[entry.Key] = entry.Value;
        }
        return kept;
    }

    /// <summary>The graphics states of a resource dictionary, without their soft masks. The content a mask applies to identifies it.</summary>
    private static PdfObject? FindIdentityStates(Dictionary<int, PdfIndirectObject> objects, PdfDictionary resources) {
        if (!resources.Items.TryGetValue("ExtGState", out PdfObject? value) || PdfObjectLookup.Resolve(objects, value) is not PdfDictionary states) return value;
        var kept = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> entry in states.Items) {
            PdfObject projected = entry.Value;
            if (PdfObjectLookup.Resolve(objects, entry.Value) is PdfDictionary state && state.Items.ContainsKey("SMask")) {
                var unmasked = new PdfDictionary();
                foreach (KeyValuePair<string, PdfObject> item in state.Items) if (item.Key != "SMask") unmasked.Items[item.Key] = item.Value;
                projected = unmasked;
            }
            kept.Items[entry.Key] = projected;
        }
        return kept;
    }

    // Only optional-content lists affect what a page paints. Others describe it, and redaction clears those.
    private static PdfDictionary FindOptionalContentProperties(Dictionary<int, PdfIndirectObject> objects, PdfDictionary resources) {
        var rendering = new PdfDictionary();
        if (PdfObjectLookup.Resolve(objects, resources.Items.TryGetValue("Properties", out PdfObject? properties) ? properties : null) is not PdfDictionary lists) return rendering;
        foreach (KeyValuePair<string, PdfObject> entry in lists.Items) {
            if (PdfObjectLookup.Resolve(objects, entry.Value) is PdfDictionary list && list.Get<PdfName>("Type")?.Name is "OCG" or "OCMD") rendering.Items[entry.Key] = entry.Value;
        }
        return rendering;
    }

    private static void AppendFormRenderingResourceIdentity(
        System.Text.StringBuilder identity,
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary pageResources,
        HashSet<PdfStream> removedForms, HashSet<string> keptFonts, Func<PdfDictionary, string, bool>? includeEntry = null) {
        const int maximumDepth = 64;
        const int maximumContexts = 16384;
        var visited = new HashSet<(PdfStream Form, PdfDictionary Resources)>();
        var formResourceIdentities = new HashSet<string>(StringComparer.Ordinal);
        int contextCount = 0;

        void AppendForms(PdfDictionary resources, int depth) {
            if (depth > maximumDepth) {
                formResourceIdentities.Add(":depth-limit");
                return;
            }
            if (!resources.Items.TryGetValue("XObject", out PdfObject? xObjectValue) ||
                PdfObjectLookup.ResolveChain(objects, xObjectValue) is not PdfDictionary xObjects) return;

            foreach (KeyValuePair<string, PdfObject> entry in xObjects.Items) {
                if (PdfObjectLookup.ResolveChain(objects, entry.Value) is not PdfStream form ||
                    PdfObjectLookup.ResolveChain(objects, form.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtype) ? subtype : null) is not PdfName { Name: "Form" }) continue;

                // These are unpainted, and the rewrite removes them, so they aren't part of what the page shows.
                if (removedForms.Contains(form)) continue;
                PdfDictionary? declaredResources = form.Dictionary.Items.TryGetValue("Resources", out PdfObject? formResourceValue)
                    ? PdfObjectLookup.ResolveChain(objects, formResourceValue) as PdfDictionary
                    : null;
                PdfDictionary effectiveResources = declaredResources ?? resources;

                var formIdentity = new System.Text.StringBuilder();
                formIdentity.Append(":OC:");
                PdfRedactionImageIdentity.AppendObjectGraph(
                    formIdentity,
                    form.Dictionary.Items.TryGetValue("OC", out PdfObject? optionalContent) ? optionalContent : null,
                    objects, includeEntry);
                formIdentity.Append(":Properties:");
                PdfRedactionImageIdentity.AppendObjectGraph(
                    formIdentity,
                    FindOptionalContentProperties(objects, effectiveResources),
                    objects, includeEntry);
                if (declaredResources != null) {
                    formIdentity.Append(":Font:");
                    PdfRedactionImageIdentity.AppendObjectGraph(formIdentity, FindIdentityFonts(objects, effectiveResources, keptFonts), objects, includeEntry);
                    formIdentity.Append(":ExtGState:");
                    PdfRedactionImageIdentity.AppendObjectGraph(formIdentity, FindIdentityStates(objects, effectiveResources), objects, includeEntry);
                } else {
                    formIdentity.Append(":inherited");
                }
                formResourceIdentities.Add(formIdentity.ToString());

                if (!visited.Add((form, effectiveResources))) continue;
                if (++contextCount > maximumContexts) {
                    formResourceIdentities.Add(":context-limit");
                    return;
                }
                AppendForms(effectiveResources, depth + 1);
            }
        }

        AppendForms(pageResources, 0);
        foreach (string formResourceIdentity in formResourceIdentities.OrderBy(static value => value, StringComparer.Ordinal)) {
            identity.Append("|R:Form").Append(formResourceIdentity);
        }
    }

    private static void AppendUnredactedPathIdentity(
        System.Text.StringBuilder identity,
        PdfReadDocument document,
        PdfReadPage page,
        IReadOnlyList<PdfPageVisualPrimitive> primitives,
        IReadOnlyList<PdfRedactionArea> pageAreas,
        IReadOnlyList<PdfPageDrawingEffectTransition> drawingEffects,
        System.Collections.Concurrent.ConcurrentDictionary<PdfPageTilingPatternResource, string> tilingSourceIdentities, Func<PdfDictionary, string, bool>? includeEntry = null) {
        for (int i = 0; i < primitives.Count; i++) {
            PdfPageVisualPrimitive primitive = primitives[i];
            double strokePadding = primitive.HasStrokePaint ? Math.Max(0D, primitive.StrokeWidth) / 2D : 0D;
            double x = primitive.X - strokePadding;
            double y = primitive.Y - strokePadding;
            double width = primitive.Width + strokePadding * 2D;
            double height = primitive.Height + strokePadding * 2D;
            PdfVisualBounds userBounds = page.TransformVisualBoundsToUser(x, y, x + width, y + height);
            if (IntersectsReviewedUnderlay(pageAreas, userBounds.Left, userBounds.Top, userBounds.Width, userBounds.Height)) continue;

            identity.Append("|P:").Append((int)primitive.Kind)
                .Append(':').AppendIdentityNumber(primitive.X)
                .Append(',').AppendIdentityNumber(primitive.Y)
                .Append(',').AppendIdentityNumber(primitive.Width)
                .Append(',').AppendIdentityNumber(primitive.Height)
                .Append(',').AppendIdentityNumber(primitive.X1)
                .Append(',').AppendIdentityNumber(primitive.Y1)
                .Append(',').AppendIdentityNumber(primitive.X2)
                .Append(',').AppendIdentityNumber(primitive.Y2)
                .Append(':').AppendIdentityNumber(primitive.StrokeWidth)
                .Append(':').Append((int)primitive.StrokeDashStyle)
                .Append(':').Append(primitive.StrokeLineCap.HasValue ? ((int)primitive.StrokeLineCap.Value).ToString(System.Globalization.CultureInfo.InvariantCulture) : "null")
                .Append(':').Append(primitive.StrokeLineJoin.HasValue ? ((int)primitive.StrokeLineJoin.Value).ToString(System.Globalization.CultureInfo.InvariantCulture) : "null")
                .Append(':').Append((int)primitive.FillRule)
                .Append(':').AppendIdentityNumber(primitive.FillOpacity)
                .Append(':').AppendIdentityNumber(primitive.StrokeOpacity);
            AppendStrokeDashIdentity(identity, primitive.StrokeDashPattern);
            AppendIdentityColor(identity, primitive.FillColor);
            AppendIdentityColor(identity, primitive.StrokeColor);
            AppendIdentityGradient(identity, primitive.FillGradient);
            AppendIdentityGradient(identity, primitive.StrokeGradient);
            AppendIdentityGradient(identity, primitive.FillRadialGradient);
            AppendIdentityGradient(identity, primitive.StrokeRadialGradient);
            if (primitive.FunctionPaint is PdfPageFunctionPaint functionPaint) {
                identity.Append(":function:");
                PdfRedactionImageIdentity.AppendObjectGraph(identity, functionPaint.Resource.SourceDictionary, document.Objects, includeEntry);
                var transform = functionPaint.InverseTransform;
                AppendIdentityNumbers(identity, new[] { transform.M11, transform.M12, transform.M21,
                    transform.M22, transform.OffsetX, transform.OffsetY });
            }
            PdfRedactionImageIdentity.AppendClip(identity, primitive.ClipPath);
            AppendIdentityTilingPattern(identity, primitive.FillTilingPattern, document, tilingSourceIdentities, includeEntry);
            AppendIdentityTilingPattern(identity, primitive.StrokeTilingPattern, document, tilingSourceIdentities, includeEntry);
            identity.Append(':').Append(primitive.PathCommands.Count);
            for (int commandIndex = 0; commandIndex < primitive.PathCommands.Count; commandIndex++) {
                OfficeIMO.Drawing.OfficePathCommand command = primitive.PathCommands[commandIndex];
                identity.Append(';').Append((int)command.Kind)
                    .Append(',').AppendIdentityNumber(command.Point.X)
                    .Append(',').AppendIdentityNumber(command.Point.Y)
                    .Append(',').AppendIdentityNumber(command.ControlPoint1.X)
                    .Append(',').AppendIdentityNumber(command.ControlPoint1.Y)
                    .Append(',').AppendIdentityNumber(command.ControlPoint2.X)
                    .Append(',').AppendIdentityNumber(command.ControlPoint2.Y);
            }
            AppendDrawingEffectIdentity(identity, document, PdfReadPage.ResolveDrawingEffect(drawingEffects, primitive.PaintOrder, contentOrderKey: primitive.ContentOrderKey), includeEntry);
        }
    }

    private static void AppendStrokeDashIdentity(
        System.Text.StringBuilder identity,
        PdfStrokeDashPattern? pattern) {
        if (!pattern.HasValue) {
            identity.Append(":dash:null");
            return;
        }

        PdfStrokeDashPattern value = pattern.Value;
        identity.Append(":dash:").AppendIdentityNumber(value.Phase);
        AppendIdentityNumbers(identity, value.Array);
    }

    private static void AppendDrawingEffectIdentity(
        System.Text.StringBuilder identity,
        PdfReadDocument document,
        PdfPageDrawingEffect effect, Func<PdfDictionary, string, bool>? includeEntry = null) {
        identity.Append(":effect:")
            .Append((int)effect.BlendMode)
            .Append(',').Append(effect.HasBlendMode ? '1' : '0')
            .Append(',').Append(effect.HasSoftMask ? '1' : '0')
            .Append(',').Append((int)effect.RenderingIntent)
            .Append(',').Append(effect.HasRenderingIntent ? '1' : '0');
        if (effect.SoftMask == null) {
            identity.Append(":smask:null");
            return;
        }
        PdfPageSoftMaskResource softMask = effect.SoftMask;
        identity.Append(":smask:")
            .Append((int)softMask.Mode)
            .Append(',').Append(softMask.HasByteExactBackdrop ? '1' : '0')
            .Append(',').Append(softMask.IsIsolated ? '1' : '0')
            .Append(',').Append(softMask.HasExplicitGroupColorSpace ? '1' : '0');
        AppendIdentityColor(identity, softMask.BackdropColor);
        if (effect.SoftMaskTransform.HasValue) {
            Matrix2D transform = effect.SoftMaskTransform.Value;
            identity.Append(":matrix:").AppendIdentityNumber(transform.A)
                .Append(',').AppendIdentityNumber(transform.B)
                .Append(',').AppendIdentityNumber(transform.C)
                .Append(',').AppendIdentityNumber(transform.D)
                .Append(',').AppendIdentityNumber(transform.E)
                .Append(',').AppendIdentityNumber(transform.F);
        } else {
            identity.Append(":matrix:null");
        }
        identity.Append(":group:");
        PdfRedactionImageIdentity.AppendObjectGraph(identity, softMask.Group, document.Objects, includeEntry);
        identity.Append(":resources:");
        PdfRedactionImageIdentity.AppendObjectGraph(identity, softMask.ParentResources, document.Objects, includeEntry);
    }

    private static void AppendIdentityTilingPattern(
        System.Text.StringBuilder identity,
        PdfPageTilingPatternPaint? pattern, PdfReadDocument document,
        System.Collections.Concurrent.ConcurrentDictionary<PdfPageTilingPatternResource, string> sourceIdentities, Func<PdfDictionary, string, bool>? includeEntry = null) {
        if (pattern is null) {
            identity.Append(":pattern:null");
            return;
        }

        OfficeIMO.Drawing.OfficeTransform transform = pattern.Transform;
        PdfPageTilingPatternResource resource = pattern.Resource;
        identity.Append(":pattern:")
            .AppendIdentityNumber(pattern.Opacity).Append(':')
            .AppendIdentityNumber(transform.M11).Append(',')
            .AppendIdentityNumber(transform.M12).Append(',')
            .AppendIdentityNumber(transform.M21).Append(',')
            .AppendIdentityNumber(transform.M22).Append(',')
            .AppendIdentityNumber(transform.OffsetX).Append(',')
            .AppendIdentityNumber(transform.OffsetY).Append(':')
            .AppendIdentityNumber(resource.HorizontalStep).Append(',')
            .AppendIdentityNumber(resource.VerticalStep).Append(',')
            .AppendIdentityNumber(resource.BoundingBoxX).Append(',')
            .AppendIdentityNumber(resource.BoundingBoxTop).Append(':')
            .AppendIdentityNumber(resource.Matrix.A).Append(',')
            .AppendIdentityNumber(resource.Matrix.B).Append(',')
            .AppendIdentityNumber(resource.Matrix.C).Append(',')
            .AppendIdentityNumber(resource.Matrix.D).Append(',')
            .AppendIdentityNumber(resource.Matrix.E).Append(',')
            .AppendIdentityNumber(resource.Matrix.F).Append(':')
            .Append(resource.Uncolored ? '1' : '0')
            .Append(resource.ConsumesInheritedLineState ? '1' : '0')
            .Append(resource.HasMalformedStrictInvocation ? '1' : '0');
        AppendIdentityColor(identity, pattern.Tint);
        identity.Append(':');
        if (!sourceIdentities.TryGetValue(resource, out string? source)) {
            using var fingerprint = new PdfObjectGraphFingerprint(document.Objects, document.ReadOptions.Limits.MaxObjectNestingDepth,
                Math.Min(1_000_000, Math.Max(16_384, document.ReadOptions.Limits.MaxIndirectObjects)),
                includeDictionaryKey: static key => !string.Equals(key, "Length", StringComparison.Ordinal),
                includeDictionaryEntry: includeEntry);
            fingerprint.AppendRoot(resource.SourceStream);
            fingerprint.AppendRoot(resource.SourceResources);
            source = Convert.ToBase64String(fingerprint.Complete());
            sourceIdentities[resource] = source;
        }
        identity.Append(source);
    }

    private static void AppendIdentityColor(System.Text.StringBuilder identity, OfficeIMO.OfficeColor? color) {
        if (!color.HasValue) {
            identity.Append(":null");
            return;
        }
        OfficeIMO.OfficeColor value = color.Value;
        identity.Append(':').Append(value.R).Append(',').Append(value.G).Append(',').Append(value.B).Append(',').Append(value.A);
    }

    private static void AppendIdentityPdfColor(System.Text.StringBuilder identity, global::OfficeIMO.OfficeColor? color) {
        if (!color.HasValue) {
            identity.Append(":null");
            return;
        }
        global::OfficeIMO.OfficeColor value = color.Value;
        identity.Append(':').AppendIdentityNumber(PdfThemeColors.Rgb(value).R)
            .Append(',').AppendIdentityNumber(PdfThemeColors.Rgb(value).G)
            .Append(',').AppendIdentityNumber(PdfThemeColors.Rgb(value).B);
    }

    private static void AppendIdentityGradient(System.Text.StringBuilder identity, OfficeIMO.Drawing.OfficeLinearGradient? gradient) {
        if (gradient == null) {
            identity.Append(":null");
            return;
        }
        identity.Append(":L,").AppendIdentityNumber(gradient.StartX).Append(',').AppendIdentityNumber(gradient.StartY)
            .Append(',').AppendIdentityNumber(gradient.EndX).Append(',').AppendIdentityNumber(gradient.EndY);
        identity.Append(',').Append((int)gradient.ColorInterpolation);
        AppendIdentityGradientStops(identity, gradient.Stops);
    }

    private static void AppendIdentityGradient(System.Text.StringBuilder identity, OfficeIMO.Drawing.OfficeRadialGradient? gradient) {
        if (gradient == null) {
            identity.Append(":null");
            return;
        }
        identity.Append(":R,").AppendIdentityNumber(gradient.StartX).Append(',').AppendIdentityNumber(gradient.StartY)
            .Append(',').AppendIdentityNumber(gradient.StartRadiusX).Append(',').AppendIdentityNumber(gradient.StartRadiusY)
            .Append(',').AppendIdentityNumber(gradient.EndX).Append(',').AppendIdentityNumber(gradient.EndY)
            .Append(',').AppendIdentityNumber(gradient.EndRadiusX).Append(',').AppendIdentityNumber(gradient.EndRadiusY);
        var transform = gradient.CoordinateTransform;
        identity.Append(',').AppendIdentityNumber(transform.M11).Append(',').AppendIdentityNumber(transform.M12)
            .Append(',').AppendIdentityNumber(transform.M21).Append(',').AppendIdentityNumber(transform.M22)
            .Append(',').AppendIdentityNumber(transform.OffsetX).Append(',').AppendIdentityNumber(transform.OffsetY);
        identity.Append(',').Append((int)gradient.ColorInterpolation);
        identity.Append(',').Append((int)gradient.SpreadMode);
        AppendIdentityColor(identity, gradient.OutsideColor);
        AppendIdentityGradientStops(identity, gradient.Stops);
    }

    private static void AppendIdentityGradientStops(System.Text.StringBuilder identity, IReadOnlyList<OfficeIMO.Drawing.OfficeGradientStop> stops) {
        identity.Append(',').Append(stops.Count);
        for (int i = 0; i < stops.Count; i++) {
            identity.Append(';').AppendIdentityNumber(stops[i].Offset);
            AppendIdentityColor(identity, stops[i].Color);
        }
    }

    private static void AppendUnredactedImageIdentity(
        System.Text.StringBuilder identity,
        PdfReadDocument document,
        PdfReadPage page,
        IReadOnlyList<PdfImagePlacement> placements,
        int pageNumber,
        IReadOnlyList<PdfRedactionArea> pageAreas,
        IReadOnlyList<PdfPageDrawingEffectTransition> drawingEffects, Func<PdfDictionary, string, bool>? includeEntry = null) {
        for (int i = 0; i < placements.Count; i++) {
            PdfImagePlacement placement = placements[i];
            if (IntersectsReviewedArea(pageAreas, placement.X, placement.Y, placement.Width, placement.Height)) continue;
            PdfStream? imageStream = null;
            if (placement.ObjectNumber > 0 &&
                document.Objects.TryGetValue(placement.ObjectNumber, out PdfIndirectObject? indirect) &&
                indirect.Value is PdfStream stream) {
                imageStream = stream;
            } else if (placement.InlineImageStream is PdfStream inlineStream) {
                imageStream = inlineStream;
            }

            identity.Append("|I:")
                .Append(pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture))
                .Append(':').AppendIdentityNumber(placement.A)
                .Append(',').AppendIdentityNumber(placement.B)
                .Append(',').AppendIdentityNumber(placement.C)
                .Append(',').AppendIdentityNumber(placement.D)
                .Append(',').AppendIdentityNumber(placement.E)
                .Append(',').AppendIdentityNumber(placement.F);
            PdfRedactionImageIdentity.Append(identity, placement, imageStream, document.Objects, includeEntry);
            AppendDrawingEffectIdentity(identity, document, PdfReadPage.ResolveDrawingEffect(drawingEffects, placement.PaintOrder, contentOrderKey: placement.ContentOrderKey), includeEntry);
        }
    }

    private static void AppendUnredactedLinkIdentity(
        System.Text.StringBuilder identity,
        PdfReadPage page,
        IReadOnlyList<PdfRedactionArea> pageAreas, HashSet<int> removedAnnotations) {
        IReadOnlyList<PdfLinkAnnotation> links = page.GetLinkAnnotations();
        for (int i = 0; i < links.Count; i++) {
            PdfLinkAnnotation link = links[i];
            if (link.SourceObjectNumber.HasValue && removedAnnotations.Contains(link.SourceObjectNumber.Value)) continue;
            if (IntersectsReviewedUnderlay(pageAreas, link.X1, link.Y1, link.Width, link.Height)) continue;

            identity.Append("|L:")
                .AppendIdentityNumber(link.X1).Append(',')
                .AppendIdentityNumber(link.Y1).Append(',')
                .AppendIdentityNumber(link.X2).Append(',')
                .AppendIdentityNumber(link.Y2);
            AppendIdentityString(identity, link.Contents);
            AppendIdentityString(identity, link.Uri);
            AppendIdentityString(identity, link.DestinationName);
            AppendIdentityString(identity, link.NamedAction);
            AppendIdentityString(identity, link.RemoteFile);
            AppendIdentityString(identity, link.RemoteDestinationName);
            identity.Append(':').Append(link.DestinationPageNumber?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "null")
                .Append(':').Append(link.DestinationMode?.ToString() ?? "null")
                .Append(':').Append(link.RemoteDestinationPageNumber?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "null")
                .Append(':').Append(link.RemoteDestinationMode?.ToString() ?? "null");
            AppendIdentityNullableNumber(identity, link.DestinationLeft);
            AppendIdentityNullableNumber(identity, link.DestinationTop);
            AppendIdentityNullableNumber(identity, link.DestinationBottom);
            AppendIdentityNullableNumber(identity, link.DestinationRight);
            AppendIdentityNullableNumber(identity, link.RemoteDestinationLeft);
            AppendIdentityNullableNumber(identity, link.RemoteDestinationTop);
            AppendIdentityNullableNumber(identity, link.RemoteDestinationBottom);
            AppendIdentityNullableNumber(identity, link.RemoteDestinationRight);
        }
    }

    private static void AppendIdentityNullableNumber(System.Text.StringBuilder identity, double? value) =>
        identity.Append(':').AppendIdentityNumber(value);

    private static void AppendIdentityString(System.Text.StringBuilder identity, string? value) {
        if (value == null) {
            identity.Append(":null");
            return;
        }
        identity.Append(':')
            .Append(value.Length.ToString(System.Globalization.CultureInfo.InvariantCulture))
            .Append(':').Append(value);
    }

    private static void AppendIdentityNumbers(
        System.Text.StringBuilder identity,
        IReadOnlyList<double> values) {
        identity.Append(':').Append(values.Count.ToString(System.Globalization.CultureInfo.InvariantCulture));
        for (int i = 0; i < values.Count; i++) {
            identity.Append(',').AppendIdentityNumber(values[i]);
        }
    }

    private static bool IntersectsReviewedArea(
        IReadOnlyList<PdfRedactionArea> areas,
        double x,
        double y,
        double width,
        double height) {
        for (int i = 0; i < areas.Count; i++) {
            PdfRedactionArea area = areas[i];
            if (area.IntersectsRectangle(x, y, width, height)) return true;
        }
        return false;
    }

    private static bool IntersectsReviewedUnderlay(
        IReadOnlyList<PdfRedactionArea> areas,
        double x,
        double y,
        double width,
        double height) {
        for (int i = 0; i < areas.Count; i++) {
            if (areas[i].IntersectsUnderlay(x, y, width, height)) return true;
        }
        return false;
    }

    private static string ComputeIdentityHash(System.Text.StringBuilder identity) {
#if NET6_0_OR_GREATER
        using var hash = System.Security.Cryptography.IncrementalHash.CreateHash(System.Security.Cryptography.HashAlgorithmName.SHA256);
        foreach (ReadOnlyMemory<char> chunk in identity.GetChunks()) hash.AppendData(System.Runtime.InteropServices.MemoryMarshal.AsBytes(chunk.Span));
        return Convert.ToBase64String(hash.GetHashAndReset());
#else
        return ComputeIdentityHash(System.Text.Encoding.Unicode.GetBytes(identity.ToString()));
#endif
    }

    private static string ComputeIdentityHash(byte[] value) {
#if NET6_0_OR_GREATER
        return Convert.ToBase64String(System.Security.Cryptography.SHA256.HashData(value));
#else
        using var sha256 = System.Security.Cryptography.SHA256.Create();
        return Convert.ToBase64String(sha256.ComputeHash(value));
#endif
    }

    private static string FormatPageBoxIdentity(PdfPageBox? box) {
        if (box == null) {
            return "null";
        }

        return string.Join(",", new[] {
            box.Left.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
            box.Bottom.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
            box.Right.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
            box.Top.ToString("R", System.Globalization.CultureInfo.InvariantCulture)
        });
    }
}
