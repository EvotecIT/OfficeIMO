namespace OfficeIMO.Pdf;

/// <summary>
/// Logical view of a single PDF page.
/// </summary>
public sealed partial class PdfLogicalPage {
    private IReadOnlyDictionary<PdfLogicalElementKind, IReadOnlyList<IPdfLogicalElement>>? _elementsByKind;
    private IReadOnlyList<PdfLogicalTextBlock>? _headers;
    private IReadOnlyList<PdfLogicalTextBlock>? _footers;
    private IReadOnlyList<PdfLogicalTextBlock>? _captions;
    private IReadOnlyList<PdfLogicalTextBlock>? _footnotes;

    private PdfLogicalPage(
        int pageNumber,
        double width,
        double height,
        int rotationDegrees,
        PdfPageGeometry geometry,
        IReadOnlyList<IPdfLogicalElement> elements,
        IReadOnlyList<PdfLogicalTextBlock> textBlocks,
        IReadOnlyList<PdfLogicalHeading> headings,
        IReadOnlyList<PdfLogicalParagraph> paragraphs,
        IReadOnlyList<PdfLogicalListItem> listItems,
        IReadOnlyList<PdfLogicalTable> tables,
        IReadOnlyList<PdfLogicalImage> images,
        IReadOnlyList<PdfLogicalLinkAnnotation> links,
        IReadOnlyList<PdfAnnotation> annotations,
        IReadOnlyList<PdfLinkAnnotation> linkAnnotations,
        IReadOnlyList<PdfLogicalFormWidget> formWidgets,
        IReadOnlyList<PdfPageAction> pageActions,
        bool hasOptionalContentUsage,
        PdfUnderstandingPageResult analysis,
        bool includesImages = true,
        bool includesFormWidgets = true) {
        PageNumber = pageNumber;
        Width = width;
        Height = height;
        RotationDegrees = rotationDegrees;
        Geometry = geometry;
        Elements = elements;
        TextBlocks = textBlocks;
        Headings = headings;
        Paragraphs = paragraphs;
        ListItems = listItems;
        Tables = tables;
        IncludesImages = includesImages;
        IncludesFormWidgets = includesFormWidgets;
        Images = images;
        Links = links;
        Annotations = annotations;
        LinkAnnotations = linkAnnotations;
        FormWidgets = formWidgets;
        PageActions = pageActions;
        HasOptionalContentUsage = hasOptionalContentUsage;
        Analysis = analysis;
    }

    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }

    /// <summary>Page width in PDF points.</summary>
    public double Width { get; }

    /// <summary>Page height in PDF points.</summary>
    public double Height { get; }

    /// <summary>Inherited page rotation normalized to 0, 90, 180, or 270.</summary>
    public int RotationDegrees { get; }

    /// <summary>Page boundary boxes and page-level presentation metadata.</summary>
    public PdfPageGeometry Geometry { get; }

    /// <summary>Inherited /MediaBox boundary, when readable.</summary>
    public PdfPageBox? MediaBox => Geometry.MediaBox;

    /// <summary>Inherited /CropBox boundary, when readable.</summary>
    public PdfPageBox? CropBox => Geometry.CropBox;

    /// <summary>Inherited /BleedBox boundary, when readable.</summary>
    public PdfPageBox? BleedBox => Geometry.BleedBox;

    /// <summary>Inherited /TrimBox boundary, when readable.</summary>
    public PdfPageBox? TrimBox => Geometry.TrimBox;

    /// <summary>Inherited /ArtBox boundary, when readable.</summary>
    public PdfPageBox? ArtBox => Geometry.ArtBox;

    /// <summary>Inherited page user-unit scale from /UserUnit, when present and positive.</summary>
    public double? UserUnit => Geometry.UserUnit;

    /// <summary>Page tab order from /Tabs, when present.</summary>
    public string? TabOrder => Geometry.TabOrder;

    /// <summary>Page display duration from /Dur, in seconds, when present.</summary>
    public double? DurationSeconds => Geometry.DurationSeconds;

    /// <summary>Page transition dictionary from /Trans, when present and readable.</summary>
    public PdfPageTransition? Transition => Geometry.Transition;

    /// <summary>True when page-level /Metadata was present.</summary>
    public bool HasPageMetadata => Geometry.HasMetadata;

    /// <summary>True when page-level /PieceInfo was present.</summary>
    public bool HasPieceInfo => Geometry.HasPieceInfo;

    internal (double Width, double Height) GetVisualPageSize() {
        PdfPageBox pageBox = GetVisualBoundaryBox();
        return PdfVisualCoordinateMapper.GetVisualSize(pageBox, RotationDegrees, Geometry.UserUnit ?? 1D);
    }

    internal PdfVisualBounds TransformBoundsToVisual(double left, double bottom, double right, double top) =>
        PdfVisualCoordinateMapper.TransformBounds(GetVisualBoundaryBox(), RotationDegrees, left, bottom, right, top, Geometry.UserUnit ?? 1D);

    internal PdfVisualBounds TransformVisualBoundsToUser(double left, double top, double right, double bottom) =>
        PdfVisualCoordinateMapper.TransformVisualBoundsToUser(GetVisualBoundaryBox(), RotationDegrees, left, top, right, bottom, Geometry.UserUnit ?? 1D);

    /// <summary>
    /// Converts a top-left visual page rectangle into PDF default user-space coordinates.
    /// This accounts for the effective crop box origin and inherited page rotation.
    /// </summary>
    public PdfPageRectangle MapVisualRectangleToUserSpace(double left, double top, double right, double bottom) {
        if (right <= left) throw new ArgumentOutOfRangeException(nameof(right), "Visual rectangle right must be greater than left.");
        if (bottom <= top) throw new ArgumentOutOfRangeException(nameof(bottom), "Visual rectangle bottom must be greater than top.");
        PdfVisualBounds mapped = TransformVisualBoundsToUser(left, top, right, bottom);
        return new PdfPageRectangle(mapped.Left, mapped.Top, mapped.Right, mapped.Bottom);
    }

    /// <summary>
    /// Converts a PDF default user-space rectangle into top-left visual page coordinates,
    /// accounting for the effective crop box, inherited rotation, and user-unit scale.
    /// </summary>
    public PdfSelectionQuad MapUserSpaceRectangleToVisual(double left, double bottom, double right, double top) {
        if (double.IsNaN(left) || double.IsInfinity(left)) throw new ArgumentOutOfRangeException(nameof(left));
        if (double.IsNaN(bottom) || double.IsInfinity(bottom)) throw new ArgumentOutOfRangeException(nameof(bottom));
        if (double.IsNaN(right) || double.IsInfinity(right) || right <= left) throw new ArgumentOutOfRangeException(nameof(right));
        if (double.IsNaN(top) || double.IsInfinity(top) || top <= bottom) throw new ArgumentOutOfRangeException(nameof(top));
        PdfVisualBounds bounds = TransformBoundsToVisual(left, bottom, right, top);
        return new PdfSelectionQuad(
            new PdfSelectionPoint(bounds.Left, bounds.Top), new PdfSelectionPoint(bounds.Right, bounds.Top),
            new PdfSelectionPoint(bounds.Right, bounds.Bottom), new PdfSelectionPoint(bounds.Left, bounds.Bottom));
    }

    /// <summary>
    /// Converts a point from top-left visual page coordinates into PDF default user-space coordinates.
    /// This accounts for the effective crop box origin and inherited page rotation.
    /// </summary>
    public PdfPagePoint MapVisualPointToUserSpace(double x, double y) {
        (double mappedX, double mappedY) = PdfVisualCoordinateMapper.TransformVisualPointToUser(
            GetVisualBoundaryBox(),
            RotationDegrees,
            x,
            y,
            Geometry.UserUnit ?? 1D);
        return new PdfPagePoint(mappedX, mappedY);
    }

    private PdfPageBox GetVisualBoundaryBox() {
        if (Geometry.EffectiveBox is PdfPageBox effectiveBox) return effectiveBox;
        if (Geometry.HasEmptyEffectiveBoxIntersection) throw new InvalidOperationException("The page CropBox does not intersect its MediaBox; visual coordinates cannot be mapped safely.");
        return new PdfPageBox("MediaBox", 0D, 0D, Width, Height);
    }

    /// <summary>Logical elements in extraction order.</summary>
    public IReadOnlyList<IPdfLogicalElement> Elements { get; }

    /// <summary>
    /// Bounded semantic-stage artifacts, reading-order evidence, classifications, and provenance for this page.
    /// </summary>
    public PdfUnderstandingPageResult Analysis { get; }

    /// <summary>Logical page elements grouped by element kind.</summary>
    public IReadOnlyDictionary<PdfLogicalElementKind, IReadOnlyList<IPdfLogicalElement>> ElementsByKind {
        get {
            if (_elementsByKind is not null) {
                return _elementsByKind;
            }

            var grouped = new Dictionary<PdfLogicalElementKind, List<IPdfLogicalElement>>();
            for (int i = 0; i < Elements.Count; i++) {
                IPdfLogicalElement element = Elements[i];
                if (!grouped.TryGetValue(element.Kind, out List<IPdfLogicalElement>? kindElements)) {
                    kindElements = new List<IPdfLogicalElement>();
                    grouped.Add(element.Kind, kindElements);
                }

                kindElements.Add(element);
            }

            var result = new Dictionary<PdfLogicalElementKind, IReadOnlyList<IPdfLogicalElement>>();
            foreach (var item in grouped) {
                result.Add(item.Key, item.Value.AsReadOnly());
            }

            _elementsByKind = new System.Collections.ObjectModel.ReadOnlyDictionary<PdfLogicalElementKind, IReadOnlyList<IPdfLogicalElement>>(result);
            return _elementsByKind;
        }
    }

    /// <summary>True when at least one logical element of the requested kind is present on this page.</summary>
    public bool HasElementKind(PdfLogicalElementKind kind) {
        return ElementsByKind.ContainsKey(kind);
    }

    /// <summary>Returns logical page elements of the requested kind.</summary>
    public IReadOnlyList<IPdfLogicalElement> GetElements(PdfLogicalElementKind kind) {
        return ElementsByKind.TryGetValue(kind, out IReadOnlyList<IPdfLogicalElement>? elements)
            ? elements
            : Array.Empty<IPdfLogicalElement>();
    }

    /// <summary>Line-level text blocks extracted from positioned text spans.</summary>
    public IReadOnlyList<PdfLogicalTextBlock> TextBlocks { get; }

    /// <summary>Heading lines inferred from fused font, geometry, outline, and tagged-PDF evidence.</summary>
    public IReadOnlyList<PdfLogicalHeading> Headings { get; }

    /// <summary>Page-header text identified by the canonical semantic pipeline.</summary>
    public IReadOnlyList<PdfLogicalTextBlock> Headers =>
        _headers ??= TextBlocks.Where(static block => block.Kind == PdfLogicalElementKind.Header).ToArray();

    /// <summary>Page-footer text identified by the canonical semantic pipeline.</summary>
    public IReadOnlyList<PdfLogicalTextBlock> Footers =>
        _footers ??= TextBlocks.Where(static block => block.Kind == PdfLogicalElementKind.Footer).ToArray();

    /// <summary>Caption text identified by the canonical semantic pipeline.</summary>
    public IReadOnlyList<PdfLogicalTextBlock> Captions =>
        _captions ??= TextBlocks.Where(static block => block.Kind == PdfLogicalElementKind.Caption).ToArray();

    /// <summary>Footnote text identified by the canonical semantic pipeline.</summary>
    public IReadOnlyList<PdfLogicalTextBlock> Footnotes =>
        _footnotes ??= TextBlocks.Where(static block => block.Kind == PdfLogicalElementKind.Footnote).ToArray();

    /// <summary>Heuristic paragraph groups built from non-table, non-list text lines.</summary>
    public IReadOnlyList<PdfLogicalParagraph> Paragraphs { get; }

    /// <summary>Detected bullet and numbered list items with marker and level hints.</summary>
    public IReadOnlyList<PdfLogicalListItem> ListItems { get; }

    /// <summary>Detected table-like regions.</summary>
    public IReadOnlyList<PdfLogicalTable> Tables { get; }

    /// <summary>True when the page draws too many lines and fills to look for table borders, so its tables come from text alone.</summary>
    internal bool HasSkippedTableBorders {
        get {
            foreach (PdfUnderstandingStageTrace stage in Analysis.Trace) {
                if (stage.SkippedTableBorders) return true;
            }
            return false;
        }
    }

    internal const string SkippedTableBordersCode = "pdf-table-borders-skipped";

    /// <summary>One sentence naming the pages with skipped table borders, or null when there are none.</summary>
    internal static string? DescribeSkippedTableBorders(IReadOnlyList<PdfLogicalPage> pages) {
        int[] skipped = pages.Where(static page => page.HasSkippedTableBorders).Select(static page => page.PageNumber).ToArray();
        return skipped.Length == 0 ? null : ListPages(skipped) + ": too many lines and fills are drawn to look for table borders, so tables that only borders reveal were kept as text.";
    }

    internal const string UnknownTextCode = "pdf-text-not-reconstructed";

    /// <summary>One sentence naming the pages with text whose characters their fonts don't tell, or null when there are none.</summary>
    internal static string? DescribeUnknownText(IReadOnlyList<PdfLogicalPage> pages) {
        int[] unknown = pages.Where(static page => page.Analysis.TextDecodingDiagnostics.Count > 0).Select(static page => page.PageNumber).ToArray();
        return unknown.Length == 0 ? null : ListPages(unknown) + ": some text was left out because its font doesn't tell which characters it shows.";
    }

    internal const string SkippedBodyTextCode = "pdf-body-artifact-text-omitted";

    /// <summary>One sentence naming the pages whose body has text marked as an artifact, or null when there are none.</summary>
    internal static string? DescribeSkippedBodyText(IReadOnlyList<PdfLogicalPage> pages) {
        // A side note or a table header repeated on the next page is shorter than this.
        const int minimumLetters = 80;
        int[] skipped = pages.Where(static page => page.Analysis.Trace.Any(static stage => stage.SkippedBodyLetters >= minimumLetters))
            .Select(static page => page.PageNumber).ToArray();
        return skipped.Length == 0 ? null : ListPages(skipped) + ": text between the other lines is marked as a page decoration (artifact) and was left out. " +
            "Load the file with PdfLoadOptions.IncludeArtifactText to keep it.";
    }

    private static string ListPages(int[] pages) {
        const int listed = 10;
        return "Page " + string.Join(", ", pages.Take(listed)) +
            (pages.Length > listed ? " and " + (pages.Length - listed).ToString(System.Globalization.CultureInfo.InvariantCulture) + " more" : string.Empty);
    }

    /// <summary>Number of visible vector drawing primitives recovered from the source page.</summary>
    /// <remarks>The source page is inspected on first use, so a damaged page can report its read error here.</remarks>
    public int VectorPrimitiveCount => GetVisualPrimitiveCounts(CancellationToken.None).Total;

    /// <summary>True when optional visual primitive inspection ran. When false, a zero primitive count
    /// describes an omitted projection and does not establish the absence of source graphics.</summary>
    /// <remarks>The source page is inspected on first use, so a damaged page can report its read error here.</remarks>
    public bool HasVisualPrimitiveCounts => GetHasVisualPrimitiveCounts(CancellationToken.None);

    internal int UnrepresentedVectorPrimitiveCount => GetUnrepresentedVectorPrimitiveCount(CancellationToken.None);

    internal bool GetHasVisualPrimitiveCounts(CancellationToken cancellationToken) =>
        GetVisualPrimitiveCounts(cancellationToken).Available;

    internal int GetUnrepresentedVectorPrimitiveCount(CancellationToken cancellationToken) =>
        GetVisualPrimitiveCounts(cancellationToken).Unrepresented;

    private PdfLogicalVisualPrimitiveCounts GetVisualPrimitiveCounts(CancellationToken cancellationToken) =>
        _visualPrimitiveCounts.GetOrCreate(this, static (page, token) => {
            PdfLogicalVisualPrimitiveCounts counts = page._visualPrimitiveCountsSource?.Invoke(token) ?? default;
            // A cancelled read is retried, so keep the source until the counts can be published.
            token.ThrowIfCancellationRequested();
            page._visualPrimitiveCountsSource = null;
            return counts;
        }, cancellationToken);

    private readonly PdfReadCache<PdfLogicalVisualPrimitiveCounts> _visualPrimitiveCounts = new();
    private Func<CancellationToken, PdfLogicalVisualPrimitiveCounts>? _visualPrimitiveCountsSource;

    /// <summary>True when the source image projection was requested. When false, an empty
    /// <see cref="Images"/> collection does not establish the absence of source images.</summary>
    public bool IncludesImages { get; }

    /// <summary>True when the source form-widget projection was requested. When false, an empty
    /// <see cref="FormWidgets"/> collection does not establish the absence of source widgets.</summary>
    public bool IncludesFormWidgets { get; }

    /// <summary>Image XObjects referenced by the page.</summary>
    public IReadOnlyList<PdfLogicalImage> Images { get; }

    /// <summary>URI, named-destination, direct-destination, named-action, and remote GoTo link annotations on the page.</summary>
    public IReadOnlyList<PdfLogicalLinkAnnotation> Links { get; }

    /// <summary>Generic page annotations read from the page, including any primary, additional, or chained actions.</summary>
    public IReadOnlyList<PdfAnnotation> Annotations { get; }

    /// <summary>Number of generic page annotations read from the page.</summary>
    public int AnnotationCount => Annotations.Count;

    /// <summary>True when the page has at least one generic annotation.</summary>
    public bool HasAnnotations => AnnotationCount > 0;

    /// <summary>Simple link annotations read from the page.</summary>
    public IReadOnlyList<PdfLinkAnnotation> LinkAnnotations { get; }

    /// <summary>AcroForm widget annotations placed on this page.</summary>
    public IReadOnlyList<PdfLogicalFormWidget> FormWidgets { get; }

    /// <summary>Page-level additional actions attached to the source page dictionary.</summary>
    public IReadOnlyList<PdfPageAction> PageActions { get; }

    /// <summary>Number of page-level additional actions attached to the source page dictionary.</summary>
    public int PageActionCount => PageActions.Count;

    /// <summary>True when the source page dictionary has page-level additional actions.</summary>
    public bool HasPageActions => PageActionCount > 0;

    /// <summary>True when the page content, an invoked resource, or a page annotation uses optional-content membership.</summary>
    public bool HasOptionalContentUsage { get; }

    /// <summary>Visible artifact-marked text spans (running headers, footers, page numbers) left out of this page.</summary>
    /// <remarks>Only editable converters use this text, so it reparses the page on first use instead of during the read.</remarks>
    internal IReadOnlyList<PdfTextSpan> OmittedArtifactTextSpans => _omittedArtifactText.GetOrCreate(this, static (page, token) => {
        IReadOnlyList<PdfTextSpan> spans = page._omittedArtifactTextSource?.Invoke(token) ?? Array.Empty<PdfTextSpan>();
        page._omittedArtifactTextSource = null;
        return spans;
    });

    /// <summary>Number of <see cref="OmittedArtifactTextSpans"/>.</summary>
    internal int OmittedArtifactTextSpanCount => OmittedArtifactTextSpans.Count;

    /// <summary>Bounded vector drawings (charts) that editable converters place as pictures.</summary>
    /// <remarks>Detected on first use unless the read already parsed the page's visual primitives.</remarks>
    internal IReadOnlyList<PdfLogicalVectorFigure> VectorFigures => _vectorFigures.GetOrCreate(this, static (page, token) => {
        IReadOnlyList<PdfLogicalVectorFigure> figures = page._vectorFiguresSource?.Invoke(token) ?? Array.Empty<PdfLogicalVectorFigure>();
        page._vectorFiguresSource = null;
        return figures;
    });

    private readonly PdfReadCache<IReadOnlyList<PdfTextSpan>> _omittedArtifactText = new();
    private Func<CancellationToken, IReadOnlyList<PdfTextSpan>>? _omittedArtifactTextSource;
    private readonly PdfReadCache<IReadOnlyList<PdfLogicalVectorFigure>> _vectorFigures = new();
    private Func<CancellationToken, IReadOnlyList<PdfLogicalVectorFigure>>? _vectorFiguresSource;

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfTextSpan> GetRetainedProjectionRuns(
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        CancellationToken cancellationToken) {
        var retained = new List<PdfTextSpan>();
        var seen = new HashSet<PdfTextSpan>();
        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
            IReadOnlyList<PdfUnderstandingWord> words = sourceLines[lineIndex].Words;
            for (int wordIndex = 0; wordIndex < words.Count; wordIndex++) {
                IReadOnlyList<PdfTextSpan> runs = words[wordIndex].SourceRuns;
                for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (seen.Add(runs[runIndex])) retained.Add(runs[runIndex]);
                }
            }
        }
        return retained.AsReadOnly();
    }

    private static IReadOnlyList<PdfUnderstandingTableCandidate> GetProjectedTableCandidates(
        PdfUnderstandingPageResult analysis,
        IReadOnlyList<PdfUnderstandingLine> retainedLines,
        IReadOnlyList<PdfTextSpan> retainedRuns,
        CancellationToken cancellationToken) {
        if (!analysis.RestrictLogicalProjectionToReadingOrder || analysis.TableCandidates.Count == 0) {
            return analysis.TableCandidates;
        }

        var retained = new HashSet<PdfTextSpan>(retainedRuns);
        var retainedLineSet = new HashSet<PdfUnderstandingLine>(retainedLines);
        var retainedWords = new HashSet<PdfUnderstandingWord>(
            retainedLines.SelectMany(static line => line.Words));
        var candidates = new List<PdfUnderstandingTableCandidate>(analysis.TableCandidates.Count);
        for (int candidateIndex = 0; candidateIndex < analysis.TableCandidates.Count; candidateIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfUnderstandingTableCandidate candidate = analysis.TableCandidates[candidateIndex];
            if (candidate.SourceKind == PdfLogicalContentSourceKind.Ocr) {
                bool hasSourceLine = candidate.SourceLines.Count > 0;
                bool linesRetained = hasSourceLine && candidate.SourceLines.All(line =>
                    retainedLineSet.Contains(line) || line.Words.All(retainedWords.Contains));
                if (linesRetained) candidates.Add(candidate);
                continue;
            }
            bool hasSourceRun = false;
            bool isRetained = true;
            for (int lineIndex = 0; lineIndex < candidate.SourceLines.Count && isRetained; lineIndex++) {
                IReadOnlyList<PdfUnderstandingWord> words = candidate.SourceLines[lineIndex].Words;
                for (int wordIndex = 0; wordIndex < words.Count && isRetained; wordIndex++) {
                    IReadOnlyList<PdfTextSpan> sourceRuns = words[wordIndex].SourceRuns;
                    for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        hasSourceRun = true;
                        if (!retained.Contains(sourceRuns[runIndex])) {
                            isRetained = false;
                            break;
                        }
                    }
                }
            }
            if (hasSourceRun && isRetained) candidates.Add(candidate);
        }
        return candidates.Count == analysis.TableCandidates.Count
            ? analysis.TableCandidates
            : candidates.AsReadOnly();
    }

    private static void ReplaceProjectionLines(
        PdfReadPage page,
        PdfStructuredPage structured,
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        CancellationToken cancellationToken) {
        structured.MutableLinesDetailed.Clear();
        var spans = new List<PdfTextSpan>();
        // A line holds a few runs, compared by reference until there are enough to be worth a set.
        const int SpansWithoutSet = 16;
        HashSet<PdfTextSpan>? seenSpans = null;
        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfUnderstandingLine sourceLine = sourceLines[lineIndex];
            spans.Clear();
            bool useSet = false;
            for (int wordIndex = 0; wordIndex < sourceLine.Words.Count; wordIndex++) {
                IReadOnlyList<PdfTextSpan> sourceRuns = sourceLine.Words[wordIndex].SourceRuns;
                for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    PdfTextSpan run = sourceRuns[runIndex];
                    if (useSet) {
                        if (seenSpans!.Add(run)) spans.Add(run);
                        continue;
                    }
                    if (ContainsReference(spans, run)) continue;
                    spans.Add(run);
                    if (spans.Count < SpansWithoutSet) continue;
                    seenSpans ??= new HashSet<PdfTextSpan>();
                    seenSpans.Clear();
                    for (int index = 0; index < spans.Count; index++) seenSpans.Add(spans[index]);
                    useSet = true;
                }
            }
            structured.MutableLinesDetailed.Add(new PdfStructuredLine {
                Y = sourceLine.BaselineY,
                XStart = sourceLine.XStart,
                XEnd = sourceLine.XEnd,
                Text = sourceLine.Text,
                FontSize = sourceLine.FontSize,
                Confidence = sourceLine.Confidence,
                Spans = Array.AsReadOnly(spans.ToArray()),
                SourceKind = sourceLine.SourceKind,
                VisualBounds = sourceLine.VisualBounds ?? CreateLineVisualBounds(page, sourceLine, spans)
            });
        }
    }

    private static bool ContainsReference(List<PdfTextSpan> spans, PdfTextSpan span) {
        for (int index = 0; index < spans.Count; index++) {
            if (ReferenceEquals(spans[index], span)) return true;
        }
        return false;
    }

    private static PdfLogicalVisualBounds? CreateLineVisualBounds(
        PdfReadPage page,
        PdfUnderstandingLine line,
        List<PdfTextSpan> spans) {
        double left = double.MaxValue;
        double bottom = double.MaxValue;
        double right = double.MinValue;
        double top = double.MinValue;
        for (int spanIndex = 0; spanIndex < spans.Count; spanIndex++) {
            PdfTextSpan span = spans[spanIndex];
            double advance = Math.Abs(span.Advance) > 0.001D
                ? span.Advance
                : span.FontSize * Math.Max(1, PdfUnicodeScalarAnalysis.CountScalars(span.Text)) * 0.55D;
            IncludeOrientedBounds(span.X, span.Y, advance, span.FontSize, span.RotationDegrees);
        }
        if (spans.Count == 0) {
            for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                PdfUnderstandingWord word = line.Words[wordIndex];
                double radians = word.RotationDegrees * Math.PI / 180D;
                double startX = Math.Cos(radians) >= 0D ? word.XStart : word.XEnd;
                double projectedWidth = Math.Max(0D, word.XEnd - word.XStart);
                double advance = word.Advance is double explicitAdvance && explicitAdvance > 0.001D
                    ? explicitAdvance
                    : Math.Abs(Math.Cos(radians)) > 0.001D && projectedWidth > 0.001D
                    ? projectedWidth / Math.Abs(Math.Cos(radians))
                    : word.FontSize * Math.Max(1, PdfUnicodeScalarAnalysis.CountScalars(word.Text)) * 0.55D;
                IncludeOrientedBounds(startX, word.BaselineY, advance, word.FontSize, word.RotationDegrees);
            }
        }
        // A line can hold some words of a run only, where the run sets the others apart with spaces.
        if (spans.Count > 0 && line.XEnd > line.XStart && spans.TrueForAll(static span => span.RotationDegrees == 0D)) {
            left = Math.Max(left, line.XStart);
            right = Math.Min(right, line.XEnd);
        }
        if (left == double.MaxValue || right <= left || top <= bottom) return null;
        PdfVisualBounds visual = page.TransformBoundsToVisual(left, bottom, right, top);
        return visual.Right > visual.Left && visual.Bottom > visual.Top
            ? new PdfLogicalVisualBounds(visual.Left, visual.Top, visual.Right, visual.Bottom)
            : null;

        void IncludeOrientedBounds(double x, double y, double advance, double fontSize, double rotationDegrees) {
            double radians = rotationDegrees * Math.PI / 180D;
            double alongX = Math.Cos(radians);
            double alongY = Math.Sin(radians);
            double normalX = -alongY;
            double normalY = alongX;
            double endX = x + alongX * advance;
            double endY = y + alongY * advance;
            double descent = Math.Max(1D, fontSize * 0.25D);
            double ascent = Math.Max(1D, fontSize);
            Include(x - normalX * descent, y - normalY * descent);
            Include(x + normalX * ascent, y + normalY * ascent);
            Include(endX - normalX * descent, endY - normalY * descent);
            Include(endX + normalX * ascent, endY + normalY * ascent);
        }

        void Include(double x, double y) {
            left = Math.Min(left, x);
            bottom = Math.Min(bottom, y);
            right = Math.Max(right, x);
            top = Math.Max(top, y);
        }
    }

    private static PdfLinkAnnotation ResolveLinkDestinationPageNumber(PdfReadDocument document, PdfLinkAnnotation link,
        CancellationToken cancellationToken) {
        if (link.DestinationPageNumber.HasValue || !link.DestinationPageObjectNumber.HasValue) {
            return link;
        }

        return link.WithDestinationPageNumber(document.GetPageNumberForObject(link.DestinationPageObjectNumber.Value, cancellationToken));
    }

    private static IReadOnlyList<PdfLogicalParagraph> BuildParagraphs(
        int pageNumber,
        List<PdfStructuredParagraph> paragraphs,
        List<PdfLogicalTextBlock> textBlocks,
        LogicalTextBlockSourceIndex textBlockSourceIndex) {
        if (paragraphs.Count == 0) {
            return Array.Empty<PdfLogicalParagraph>();
        }

        var textBlockLookup = new Dictionary<(long BaselineY, long XStart, string Text), Queue<PdfLogicalTextBlock>>();
        for (int i = 0; i < textBlocks.Count; i++) {
            PdfLogicalTextBlock block = textBlocks[i];
            if (block.Kind != PdfLogicalElementKind.TextBlock) {
                continue;
            }

            var key = CreateTextBlockLookupKey(block.BaselineY, block.XStart, block.Text);
            if (!textBlockLookup.TryGetValue(key, out Queue<PdfLogicalTextBlock>? blocks)) {
                blocks = new Queue<PdfLogicalTextBlock>();
                textBlockLookup.Add(key, blocks);
            }

            blocks.Enqueue(block);
        }

        var result = new List<PdfLogicalParagraph>(paragraphs.Count);
        var textBlockIndexes = new Dictionary<PdfLogicalTextBlock, int>();
        for (int blockIndex = 0; blockIndex < textBlocks.Count; blockIndex++) {
            textBlockIndexes[textBlocks[blockIndex]] = blockIndex;
        }
        var claimedLines = new HashSet<PdfLogicalTextBlock>();
        for (int i = 0; i < paragraphs.Count; i++) {
            var paragraph = paragraphs[i];
            var lines = new List<PdfLogicalTextBlock>(paragraph.Lines.Count);
            for (int lineIndex = 0; lineIndex < paragraph.Lines.Count; lineIndex++) {
                var line = paragraph.Lines[lineIndex];
                var key = CreateTextBlockLookupKey(line.Y, line.XStart, line.Text.Trim());
                PdfLogicalTextBlock? block = textBlockLookup.TryGetValue(key, out Queue<PdfLogicalTextBlock>? blocks) && blocks.Count > 0
                    ? blocks.Dequeue()
                    : textBlockSourceIndex.Find(line, PdfLogicalElementKind.TextBlock);
                if (block is not null && claimedLines.Add(block)) lines.Add(block);
            }

            if (lines.Count > 0) {
                int start = 0;
                for (int lineIndex = 1; lineIndex <= lines.Count; lineIndex++) {
                    bool boundary = lineIndex == lines.Count ||
                        textBlockIndexes[lines[lineIndex]] != textBlockIndexes[lines[lineIndex - 1]] + 1;
                    if (!boundary) continue;
                    result.Add(PdfLogicalParagraph.From(pageNumber, lines.GetRange(start, lineIndex - start)));
                    start = lineIndex;
                }
            }
        }

        return result.AsReadOnly();
    }

    private static PdfStructuredPage CreateStructuredProjection(
        PdfReadPage page,
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        IReadOnlyList<PdfUnderstandingTableCandidate> tableCandidates,
        PdfUnderstandingPageResult analysis,
        PdfTextLayoutOptions? options,
        bool includeVisualEvidence,
        out PdfRunSet? tableSourceRuns,
        CancellationToken cancellationToken) {
        var structured = new PdfStructuredPage();
        ReplaceProjectionLines(page, structured,
            SplitTableProjectionLines(sourceLines, tableCandidates, analysis, options, out tableSourceRuns, cancellationToken),
            cancellationToken);
        for (int tableIndex = 0; tableIndex < tableCandidates.Count; tableIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfUnderstandingTableCandidate candidate = tableCandidates[tableIndex];
            if (candidate.SourceKind != PdfLogicalContentSourceKind.Native) continue;
            bool containsLeaders = string.Equals(candidate.DetectionKind, "leaders", StringComparison.OrdinalIgnoreCase);
            // Logical tables come directly from the candidates. Only visual evidence needs
            // a second table representation, except for leader rows projected as their own elements.
            if (!includeVisualEvidence && !containsLeaders) continue;
            PdfStructuredTable table = candidate.ToStructuredTable(
                page,
                analysis.ConsumeWork,
                analysis.CancellationCheck);
            ContentStructureExtractor.NormalizeDetectedTable(table);
            if (includeVisualEvidence) structured.MutableTablesDetailed.Add(table);
            if (containsLeaders) {
                for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
                    string[] row = table.Rows[rowIndex];
                    if (row.Length >= 2) ContentStructureExtractor.AddLeaderRow(structured, row[0], row[1]);
                }
            }
        }

        return structured;
    }

    /// <summary>The first region analysed for each placement on a page, built once for all of the page's images.</summary>
    private static Dictionary<PdfImagePlacement, PdfUnderstandingImageRegion>? IndexImageRegions(IReadOnlyList<PdfUnderstandingImageRegion> regions) {
        if (regions.Count == 0) return null;
        var regionsByPlacement = new Dictionary<PdfImagePlacement, PdfUnderstandingImageRegion>(regions.Count);
        for (int regionIndex = 0; regionIndex < regions.Count; regionIndex++) {
            PdfUnderstandingImageRegion region = regions[regionIndex];
            if (!regionsByPlacement.TryGetValue(region.Placement, out _)) regionsByPlacement[region.Placement] = region;
        }
        return regionsByPlacement;
    }

    private static IReadOnlyList<PdfUnderstandingImageRegion> MatchImageRegions(
        IReadOnlyList<PdfImagePlacement> placements,
        Dictionary<PdfImagePlacement, PdfUnderstandingImageRegion>? regionsByPlacement) {
        if (placements.Count == 0 || regionsByPlacement == null) return Array.Empty<PdfUnderstandingImageRegion>();
        List<PdfUnderstandingImageRegion>? result = null;
        for (int placementIndex = 0; placementIndex < placements.Count; placementIndex++) {
            if (regionsByPlacement.TryGetValue(placements[placementIndex], out PdfUnderstandingImageRegion? region)) {
                (result ??= new List<PdfUnderstandingImageRegion>(placements.Count - placementIndex)).Add(region);
            }
        }
        return result == null ? Array.Empty<PdfUnderstandingImageRegion>() : result.AsReadOnly();
    }

    private static IReadOnlyList<PdfLogicalParagraph> BuildParagraphsFromSemanticRegions(
        int pageNumber,
        List<PdfLogicalTextBlock> textBlocks,
        Dictionary<PdfLogicalTextBlock, PdfUnderstandingSemanticElement> semanticByTextBlock) {
        var result = new List<PdfLogicalParagraph>();
        var current = new List<PdfLogicalTextBlock>();
        PdfUnderstandingSemanticElement? currentSemantic = null;
        // The mark and the lines of a note are read together, also where other text stands between them.
        ILookup<PdfUnderstandingSemanticElement, PdfLogicalTextBlock>? notes =
            textBlocks.Exists(static block => block.Kind == PdfLogicalElementKind.Footnote)
                ? textBlocks.Where(block => block.Kind == PdfLogicalElementKind.Footnote && semanticByTextBlock.ContainsKey(block))
                    .ToLookup(block => semanticByTextBlock[block])
                : null;

        for (int blockIndex = 0; blockIndex < textBlocks.Count; blockIndex++) {
            PdfLogicalTextBlock block = textBlocks[blockIndex];
            if (block.Kind == PdfLogicalElementKind.Footnote && semanticByTextBlock.TryGetValue(block, out PdfUnderstandingSemanticElement? note)) {
                FlushCurrent();
                if (ReferenceEquals(notes![note].First(), block)) result.Add(PdfLogicalParagraph.From(pageNumber, notes[note].ToArray()));
                continue;
            }
            if (block.Kind != PdfLogicalElementKind.TextBlock || block.IsTableContent) {
                FlushCurrent();
                continue;
            }

            semanticByTextBlock.TryGetValue(block, out PdfUnderstandingSemanticElement? semantic);
            if (semantic?.Kind == PdfUnderstandingSemanticKind.Table) {
                FlushCurrent();
                continue;
            }
            if (current.Count > 0 && !ReferenceEquals(currentSemantic, semantic)) FlushCurrent();
            currentSemantic = semantic;
            current.Add(block);
        }
        FlushCurrent();
        return result.Count == 0 ? Array.Empty<PdfLogicalParagraph>() : result.AsReadOnly();

        void FlushCurrent() {
            if (current.Count == 0) return;
            PdfLogicalParagraph paragraph = PdfLogicalParagraph.From(pageNumber, current, currentSemantic?.Region.Text);
            paragraph.TaggedParagraph = currentSemantic?.TaggedParagraph;
            result.Add(paragraph);
            current = new List<PdfLogicalTextBlock>();
            currentSemantic = null;
        }
    }

    private static (long BaselineY, long XStart, string Text) CreateTextBlockLookupKey(double baselineY, double xStart, string text) =>
        (BitConverter.DoubleToInt64Bits(baselineY), BitConverter.DoubleToInt64Bits(xStart), text);

    private static IReadOnlyList<PdfLogicalListItem> BuildListItems(
        int pageNumber,
        List<PdfStructuredListItem> listItems,
        List<PdfLogicalTextBlock> textBlocks,
        Dictionary<PdfLogicalTextBlock, PdfUnderstandingSemanticElement> semanticByTextBlock,
        Dictionary<(PdfLogicalElementKind Kind, long BaselineY, long XStart, string Text), Queue<PdfLogicalTextBlock>>? textBlockLookup,
        LogicalTextBlockSourceIndex? textBlockSourceIndex,
        PdfUnderstandingPageResult analysis,
        IReadOnlyList<PdfLogicalLinkAnnotation> links) {
        if (listItems.Count == 0 && analysis.ContentsEntries.Count == 0 && analysis.TaggedListItems.Count == 0 &&
            !textBlocks.Exists(static block => block.Kind == PdfLogicalElementKind.ListItem)) {
            return Array.Empty<PdfLogicalListItem>();
        }
        var result = new List<PdfLogicalListItem>(Math.Max(listItems.Count, 4));
        var represented = new HashSet<PdfLogicalTextBlock>();
        AddContentsItems(pageNumber, textBlocks, analysis, links, result, represented);
        int firstVisualItem = result.Count;
        // Text that no longer belongs to its item is ordinary text, even where its tag says list.
        HashSet<PdfLogicalTextBlock> released = AddTaggedListItems(pageNumber, textBlocks, semanticByTextBlock, analysis, result, represented);
        // Some producers tag "List Bullet 2" items as separate flat lists, so tagged items also take
        // the nesting their indentation shows.
        var indentationLevelled = new HashSet<PdfLogicalListItem>(result.Skip(firstVisualItem));
        var semanticGroups = new Dictionary<PdfUnderstandingSemanticElement, List<PdfLogicalTextBlock>>();
        for (int blockIndex = 0; blockIndex < textBlocks.Count; blockIndex++) {
            PdfLogicalTextBlock block = textBlocks[blockIndex];
            if (represented.Contains(block) || released.Contains(block) || block.Kind != PdfLogicalElementKind.ListItem ||
                !semanticByTextBlock.TryGetValue(block, out PdfUnderstandingSemanticElement? semantic) ||
                semantic.Kind != PdfUnderstandingSemanticKind.ListItem ||
                !PreservesListContinuationOwnership(semantic)) continue;
            if (!semanticGroups.TryGetValue(semantic, out List<PdfLogicalTextBlock>? group)) {
                group = new List<PdfLogicalTextBlock>();
                semanticGroups.Add(semantic, group);
            }
            group.Add(block);
        }
        for (int i = 0; i < listItems.Count; i++) {
            var item = listItems[i];
            PdfLogicalTextBlock? block = FindTextBlock(item.Line, textBlockLookup!, textBlockSourceIndex!, PdfLogicalElementKind.ListItem);
            if (block is not null && !represented.Contains(block) && !released.Contains(block)) {
                semanticByTextBlock.TryGetValue(block, out PdfUnderstandingSemanticElement? semantic);
                IReadOnlyList<PdfLogicalTextBlock> lines = semantic is not null && semanticGroups.TryGetValue(semantic, out List<PdfLogicalTextBlock>? group)
                    ? group
                    : new[] { block };
                AddItem(lines, block, semantic, item.Level, item.Marker, item.Text);
                for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) represented.Add(lines[lineIndex]);
            }
        }

        for (int blockIndex = 0; blockIndex < textBlocks.Count; blockIndex++) {
            PdfLogicalTextBlock block = textBlocks[blockIndex];
            if (block.Kind != PdfLogicalElementKind.ListItem || represented.Contains(block) || released.Contains(block)) continue;
            semanticByTextBlock.TryGetValue(block, out PdfUnderstandingSemanticElement? semantic);
            IReadOnlyList<PdfLogicalTextBlock> lines = semantic is not null && semanticGroups.TryGetValue(semantic, out List<PdfLogicalTextBlock>? group)
                ? group
                : new[] { block };
            bool parsed = ContentStructureExtractor.TryParseListItemText(
                block.Text,
                out string marker,
                out string text,
                out int level,
                knownItem: true);
            string firstLineText = parsed ? text : block.Text;
            AddItem(lines, block, semantic, level, parsed ? marker : string.Empty, firstLineText);
            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) represented.Add(lines[lineIndex]);
        }

        // Tagged items are collected before untagged ones; both passes read the items in reading order.
        var layout = new ListLayout(textBlocks, represented);
        List<PdfLogicalListItem> visualItems = layout.InReadingOrder(result.Skip(firstVisualItem));
        AssignIndentationLevels(visualItems, layout, indentationLevelled);
        ResolveAmbiguousMarkers(visualItems, layout);
        return result.AsReadOnly();

        void AddItem(IReadOnlyList<PdfLogicalTextBlock> lines, PdfLogicalTextBlock anchor, PdfUnderstandingSemanticElement? semantic, int level, string marker, string firstLineText) {
            level = semantic?.Level ?? level;
            for (int start = 0; start < lines.Count;) {
                int end = start + 1;
                while (end < lines.Count && !StartsWithLetterBullet(lines[end])) end++;
                IReadOnlyList<PdfLogicalTextBlock> itemLines = start == 0 && end == lines.Count ? lines : lines.Skip(start).Take(end - start).ToArray();
                bool nested = start > 0, letterBullet = nested || StartsWithLetterBullet(itemLines[0]);
                IReadOnlyList<string> lineTexts = letterBullet
                    ? BuildListItemLineTexts(itemLines, itemLines[0], itemLines[0].Text.TrimStart().Substring(1).Trim())
                    : BuildListItemLineTexts(itemLines, anchor, firstLineText);
                result.Add(new PdfLogicalListItem(
                    pageNumber,
                    nested ? level + 1 : level,
                    letterBullet ? "o" : marker,
                    PdfLogicalInlineText.JoinLines(itemLines, lineTexts),
                    itemLines,
                    lineTexts,
                    semantic?.Confidence,
                    semantic?.Evidence));
                if (semantic?.Level is null) indentationLevelled.Add(result[result.Count - 1]);
                start = end;
            }
        }
    }

    /// <summary>
    /// Word processors draw the round bullet of a nested item as the letter "o" of a font of its own; the font tells it from a word.
    /// </summary>
    private static bool StartsWithLetterBullet(PdfLogicalTextBlock line) {
        string text = line.Text.TrimStart();
        if (text.Length < 3 || text[0] != 'o' || !char.IsWhiteSpace(text[1])) return false;
        PdfLogicalTextRun[] runs = line.Runs.Where(static run => !string.IsNullOrWhiteSpace(run.Text)).Take(2).ToArray();
        return runs.Length == 2 && runs[0].Text.Trim() == "o" && !string.Equals(runs[0].BaseFont, runs[1].BaseFont, StringComparison.Ordinal);
    }

    /// <summary>Reading-order positions of the page's lines, and which of them belong to list items.</summary>
    private sealed class ListLayout {
        private readonly List<PdfLogicalTextBlock> _textBlocks;
        private readonly HashSet<PdfLogicalTextBlock> _listLines;
        private readonly Dictionary<PdfLogicalTextBlock, int> _positions;

        internal ListLayout(List<PdfLogicalTextBlock> textBlocks, HashSet<PdfLogicalTextBlock> listLines) {
            _textBlocks = textBlocks;
            _listLines = listLines;
            _positions = new Dictionary<PdfLogicalTextBlock, int>(textBlocks.Count);
            // Walk backwards so a block listed twice keeps its first position.
            for (int index = textBlocks.Count - 1; index >= 0; index--) _positions[textBlocks[index]] = index;
        }

        internal List<PdfLogicalListItem> InReadingOrder(IEnumerable<PdfLogicalListItem> items) {
            List<PdfLogicalListItem> list = items.ToList();
            if (!list.TrueForAll(item => _positions.ContainsKey(item.Line))) return list;
            return list.OrderBy(item => _positions[item.Line]).ToList();
        }

        /// <summary>
        /// True when a paragraph that is not part of a list lies between the two items. Text indented past both
        /// markers is a wrapped line of the item above, not a paragraph.
        /// </summary>
        internal bool HasTextBetween(PdfLogicalListItem previous, PdfLogicalListItem next) {
            double markerStart = Math.Min(previous.Line.XStart, next.Line.XStart) + 1D;
            int from = -1;
            foreach (PdfLogicalTextBlock line in previous.Lines) {
                if (_positions.TryGetValue(line, out int position)) from = Math.Max(from, position);
            }
            if (from < 0 || !_positions.TryGetValue(next.Line, out int to)) return false;
            for (int index = from + 1; index < to; index++) {
                PdfLogicalTextBlock block = _textBlocks[index];
                if (!_listLines.Contains(block) && block.XStart <= markerStart && !string.IsNullOrWhiteSpace(block.Text)) return true;
            }
            return false;
        }
    }

    /// <summary>Reads "(v)" after "(iv)" as Roman and "(i)" after "(h)" as a letter, within each run of list items.</summary>
    private static void ResolveAmbiguousMarkers(List<PdfLogicalListItem> items, ListLayout layout) {
        var previous = new Dictionary<int, PdfLogicalListMarker>();
        for (int index = 0; index < items.Count; index++) {
            PdfLogicalListItem item = items[index];
            if (index > 0 && !ContinuesList(items[index - 1], item, layout)) previous.Clear();
            foreach (int deeper in previous.Keys.Where(level => level > item.Level).ToList()) previous.Remove(deeper);
            PdfLogicalListMarker marker = item.MarkerInfo;
            if (previous.TryGetValue(item.Level, out PdfLogicalListMarker before)) {
                marker = marker.ResolveBeside(before, item.Marker);
                item.MarkerInfo = marker;
            } else if (FindNextAtLevel(items, index, layout) is PdfLogicalListItem next) {
                // The first item has no item before it: "(i)" followed by "(j)" is a letter, "(v)" followed by "(vi)" Roman.
                marker = marker.ResolveBeside(next.MarkerInfo, item.Marker);
                item.MarkerInfo = marker;
            }
            previous[item.Level] = marker;
        }
    }

    private static PdfLogicalListItem? FindNextAtLevel(List<PdfLogicalListItem> items, int index, ListLayout layout) {
        int level = items[index].Level;
        for (int next = index + 1; next < items.Count && ContinuesList(items[next - 1], items[next], layout); next++) {
            if (items[next].Level < level) return null;
            if (items[next].Level == level) return items[next];
        }
        return null;
    }

    /// <summary>
    /// Many PDFs show nesting only by indentation: "• Archive" drawn 18 pt right of "• Retire" is its child.
    /// Items that follow each other closely, with no other text between them, form one list; within it each distinct
    /// indentation of the item text is one level deeper. A dotted number ("1.2") keeps the deeper of its own and its
    /// indentation level.
    /// </summary>
    private static void AssignIndentationLevels(List<PdfLogicalListItem> items, ListLayout layout, HashSet<PdfLogicalListItem> eligible) {
        int groupStart = 0;
        for (int index = 0; index <= items.Count; index++) {
            if (index < items.Count && index > groupStart && ContinuesList(items[index - 1], items[index], layout)) continue;
            if (index > groupStart) AssignGroupLevels(items, groupStart, index, eligible);
            groupStart = index;
        }
    }

    private static bool ContinuesList(PdfLogicalListItem previous, PdfLogicalListItem next, ListLayout layout) {
        double previousBaseline = previous.Lines[previous.Lines.Count - 1].BaselineY;
        double gap = previousBaseline - next.Line.BaselineY;
        double size = Math.Max(Math.Max(previous.Line.FontSize, next.Line.FontSize), 1D);
        return gap > 0D && gap <= size * 3D && !layout.HasTextBetween(previous, next);
    }

    private static void AssignGroupLevels(List<PdfLogicalListItem> items, int start, int end, HashSet<PdfLogicalListItem> eligible) {
        if (end - start < 2) return;
        var markers = new double[end - start];
        var bodies = new double[end - start];
        bool measured = true;
        double size = 0D;
        for (int index = start; index < end; index++) {
            if (!eligible.Contains(items[index])) return;
            markers[index - start] = items[index].Line.XStart;
            if (TryGetBodyStart(items[index], out double body)) bodies[index - start] = body;
            else measured = false;
            size = Math.Max(size, items[index].Line.FontSize);
        }

        // A nested item moves both its marker and its text right. Labels of different widths move only one of them:
        // the marker when labels are right-aligned ("i." and "viii."), the text when a space follows a left-aligned
        // label ("1." and "100.").
        double step = Math.Max(6D, size * 0.75D);
        int[] markerLevels = IndentationLevels(markers, step);
        int[] bodyLevels = measured ? IndentationLevels(bodies, step) : markerLevels;
        for (int index = start; index < end; index++) {
            PdfLogicalListItem item = items[index];
            item.Level = Math.Max(item.Level, Math.Min(markerLevels[index - start], bodyLevels[index - start]));
        }
    }

    /// <summary>Numbers distinct indentations from 1; a nesting step is wider than one marker character.</summary>
    private static int[] IndentationLevels(double[] positions, double step) {
        double[] indents = (double[])positions.Clone();
        Array.Sort(indents);
        var levelStarts = new List<double> { indents[0] };
        for (int i = 1; i < indents.Length; i++) {
            if (indents[i] - levelStarts[levelStarts.Count - 1] > step) levelStarts.Add(indents[i]);
        }

        var levels = new int[positions.Length];
        for (int index = 0; index < positions.Length; index++) {
            levels[index] = 1;
            for (int level = 1; level < levelStarts.Count; level++) {
                if (positions[index] - levelStarts[level] >= -step / 2D) levels[index] = level + 1;
            }
        }
        return levels;
    }

    /// <summary>Where the item's text starts after its marker; the line start when the line holds no marker.</summary>
    private static bool TryGetBodyStart(PdfLogicalListItem item, out double x) {
        PdfLogicalTextBlock line = item.Line;
        x = line.XStart;
        string text = line.Text;
        int first = 0;
        while (first < text.Length && char.IsWhiteSpace(text[first])) first++;
        if (item.Text.Length == 0 || first == text.Length) return false;
        // The item text runs on over wrapped lines; its first word is on this one.
        int probeLength = 0;
        while (probeLength < item.Text.Length && probeLength < 12 && !char.IsWhiteSpace(item.Text[probeLength])) probeLength++;
        if (probeLength == 0) return false;
        string probe = item.Text.Substring(0, probeLength);
        if (string.CompareOrdinal(text, first, probe, 0, probe.Length) == 0) return true;
        int body = text.IndexOf(probe, first + 1, StringComparison.Ordinal);
        return body > first && PdfLogicalInlineText.TryGetCharacterStart(line, body, out x);
    }

    private static bool PreservesListContinuationOwnership(PdfUnderstandingSemanticElement semantic) {
        if (semantic.Evidence.Any(static evidence =>
                string.Equals(evidence.Code, "semantic-tagged-pdf-role", StringComparison.Ordinal))) return true;
        if (semantic.Region.Lines.Count < 2 ||
            !semantic.Evidence.Any(static evidence =>
                string.Equals(evidence.Code, "semantic-list-marker", StringComparison.Ordinal)) ||
            !ContentStructureExtractor.IsListItemText(semantic.Region.Lines[0].Text)) return false;
        for (int lineIndex = 1; lineIndex < semantic.Region.Lines.Count; lineIndex++) {
            if (ContentStructureExtractor.IsListItemText(semantic.Region.Lines[lineIndex].Text)) return false;
        }
        return true;
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<string> BuildListItemLineTexts(
        IReadOnlyList<PdfLogicalTextBlock> lines,
        PdfLogicalTextBlock anchor,
        string anchorText) {
        var result = new string[lines.Count];
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            result[lineIndex] = ReferenceEquals(lines[lineIndex], anchor)
                ? anchorText
                : lines[lineIndex].Text.Trim();
        }
        return Array.AsReadOnly(result);
    }

    private static IReadOnlyList<PdfLogicalHeading> BuildHeadings(
        int pageNumber,
        List<PdfStructuredHeading> headings,
        List<PdfLogicalTextBlock> textBlocks,
        Dictionary<PdfLogicalTextBlock, PdfUnderstandingSemanticElement> semanticByTextBlock,
        SemanticElementIndex semanticIndex,
        Dictionary<(PdfLogicalElementKind Kind, long BaselineY, long XStart, string Text), Queue<PdfLogicalTextBlock>>? textBlockLookup,
        LogicalTextBlockSourceIndex? textBlockSourceIndex) {
        if (headings.Count == 0 && !textBlocks.Exists(static block => block.Kind == PdfLogicalElementKind.Heading)) {
            return Array.Empty<PdfLogicalHeading>();
        }
        var result = new List<PdfLogicalHeading>(Math.Max(headings.Count, 4));
        var resultSemantics = new List<PdfUnderstandingSemanticElement?>(Math.Max(headings.Count, 4));
        var represented = new HashSet<PdfLogicalTextBlock>();
        for (int i = 0; i < headings.Count; i++) {
            var heading = headings[i];
            PdfLogicalTextBlock? block = FindTextBlock(heading.Line, textBlockLookup!, textBlockSourceIndex!, PdfLogicalElementKind.Heading);
            if (block is not null) {
                PdfUnderstandingSemanticElement? semantic = semanticByTextBlock.TryGetValue(block, out PdfUnderstandingSemanticElement? aligned)
                    ? aligned
                    : semanticIndex.Find(block.BaselineY, block.XStart, block.Text, block.Spans);
                result.Add(new PdfLogicalHeading(
                    pageNumber,
                    semantic?.Level ?? heading.Level,
                    heading.Text,
                    heading.FontSize,
                    block,
                    semantic?.Confidence ?? 0.82D,
                    semantic?.Evidence));
                resultSemantics.Add(semantic);
                represented.Add(block);
            }
        }

        for (int i = 0; i < textBlocks.Count; i++) {
            PdfLogicalTextBlock block = textBlocks[i];
            if (block.Kind != PdfLogicalElementKind.Heading || represented.Contains(block)) continue;
            PdfUnderstandingSemanticElement? semantic = semanticByTextBlock.TryGetValue(block, out PdfUnderstandingSemanticElement? aligned)
                ? aligned
                : semanticIndex.Find(block.BaselineY, block.XStart, block.Text, block.Spans);
            result.Add(new PdfLogicalHeading(
                pageNumber,
                semantic?.Level ?? 1,
                block.Text,
                block.FontSize,
                block,
                semantic?.Confidence ?? 0.65D,
                semantic?.Evidence));
            resultSemantics.Add(semantic);
        }

        return JoinWrappedHeadingLines(result, resultSemantics);
    }

    private static bool IsWrappedHeadingLine(PdfLogicalTextBlock previous, PdfLogicalTextBlock line, double maximumSpacing) {
        double gap = previous.BaselineY - line.BaselineY;
        double size = Math.Max(previous.FontSize, line.FontSize);
        if (gap <= 0D || size <= 0D || gap > size * maximumSpacing || Math.Abs(previous.FontSize - line.FontSize) > 0.5D) return false;
        if (Math.Abs(previous.XStart - line.XStart) > Math.Max(2D, size * 0.25D)) return false;
        // Wrapping fills the first line; a short line over a longer one is a separate heading above it.
        if (previous.XEnd - previous.XStart < (line.XEnd - line.XStart) * 0.8D) return false;
        return !ContentStructureExtractor.EndsWithSentenceTerminal(previous.Text);
    }

    /// <summary>
    /// A heading region that wraps onto several lines ("Executive security" / "summary" beside a logo) is one
    /// heading. Lines are joined when they come from the same semantic region and follow each other.
    /// </summary>
    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfLogicalHeading> JoinWrappedHeadingLines(
        List<PdfLogicalHeading> headings,
        List<PdfUnderstandingSemanticElement?> semantics) {
        if (headings.Count < 2 || semantics.Count != headings.Count) return headings.AsReadOnly();
        var result = new List<PdfLogicalHeading>(headings.Count);
        PdfUnderstandingSemanticElement? previousSemantic = null;
        for (int index = 0; index < headings.Count; index++) {
            PdfLogicalHeading heading = headings[index];
            PdfUnderstandingSemanticElement? semantic = semantics[index];
            if (result.Count > 0 && semantic is not null && ReferenceEquals(semantic, previousSemantic) &&
                semantic.Region.Lines.Count > 1) {
                PdfLogicalHeading previous = result[result.Count - 1];
                // A tagged heading keeps the producer's line spacing, so only its geometry is relaxed.
                bool tagged = semantic.Evidence.Any(static evidence =>
                    string.Equals(evidence.Code, "semantic-tagged-pdf-role", StringComparison.Ordinal));
                if (previous.Level == heading.Level &&
                    IsWrappedHeadingLine(previous.Lines[previous.Lines.Count - 1], heading.Line, tagged ? 2.2D : 1.45D)) {
                    result[result.Count - 1] = previous.WithContinuation(heading);
                    continue;
                }
            }
            result.Add(heading);
            previousSemantic = semantic;
        }
        return result.AsReadOnly();
    }

    private static PdfLogicalElementKind? ToLogicalKind(
        PdfUnderstandingSemanticElement? semantic,
        PdfStructuredLine line,
        bool isStructuredHeading) => semantic?.Kind switch {
        PdfUnderstandingSemanticKind.Heading when isStructuredHeading || SupportsRegionHeadingProjection(semantic, line) => PdfLogicalElementKind.Heading,
        PdfUnderstandingSemanticKind.ListItem => PdfLogicalElementKind.ListItem,
        PdfUnderstandingSemanticKind.Header => PdfLogicalElementKind.Header,
        PdfUnderstandingSemanticKind.Footer => PdfLogicalElementKind.Footer,
        PdfUnderstandingSemanticKind.Caption => PdfLogicalElementKind.Caption,
        PdfUnderstandingSemanticKind.Footnote => PdfLogicalElementKind.Footnote,
        _ => null
    };

    private static bool SupportsRegionHeadingProjection(PdfUnderstandingSemanticElement semantic, PdfStructuredLine line) {
        if (HasExplicitStructuralEvidence(semantic)) return true;
        if (semantic.Region.Lines.Count == 1) return true;
        double[] sizes = semantic.Region.Lines.Select(static candidate => candidate.FontSize).OrderBy(static size => size).ToArray();
        double median = sizes[(sizes.Length - 1) / 2];
        double largest = sizes[sizes.Length - 1];
        // A display title wrapped over a few lines keeps one size throughout.
        if (sizes.Length <= 3 && largest - sizes[0] <= 0.5D) return true;
        return line.FontSize >= largest * 0.95D && line.FontSize >= median * 1.15D;
    }

    private static PdfUnderstandingSemanticElement SelectBestSemanticElement(HashSet<PdfUnderstandingSemanticElement> matches) {
        if (matches.Count == 1) {
            foreach (PdfUnderstandingSemanticElement only in matches) return only;
        }
        return SelectBestSemanticElement(matches.ToArray());
    }

    private static PdfUnderstandingSemanticElement SelectBestSemanticElement(
        IReadOnlyList<PdfUnderstandingSemanticElement> matches) => matches
            .OrderByDescending(HasExplicitStructuralEvidence)
            .ThenBy(static element => element.Region.Lines.Count)
            .ThenByDescending(static element => element.Confidence)
            .First();

    private static bool HasExplicitStructuralEvidence(PdfUnderstandingSemanticElement element) =>
        element.Evidence.Any(static evidence =>
            string.Equals(evidence.Code, "semantic-outline-heading", StringComparison.Ordinal) ||
            string.Equals(evidence.Code, "semantic-tagged-pdf-role", StringComparison.Ordinal));

    private static Dictionary<(PdfLogicalElementKind Kind, long BaselineY, long XStart, string Text), Queue<PdfLogicalTextBlock>>
        CreateLogicalTextBlockLookup(List<PdfLogicalTextBlock> textBlocks) {
        var lookup = new Dictionary<(PdfLogicalElementKind Kind, long BaselineY, long XStart, string Text), Queue<PdfLogicalTextBlock>>();
        for (int index = 0; index < textBlocks.Count; index++) {
            PdfLogicalTextBlock block = textBlocks[index];
            var key = (block.Kind, BitConverter.DoubleToInt64Bits(block.BaselineY), BitConverter.DoubleToInt64Bits(block.XStart), block.Text);
            if (!lookup.TryGetValue(key, out Queue<PdfLogicalTextBlock>? blocks)) {
                blocks = new Queue<PdfLogicalTextBlock>();
                lookup.Add(key, blocks);
            }
            blocks.Enqueue(block);
        }
        return lookup;
    }

    private static PdfLogicalTextBlock? FindTextBlock(
        PdfStructuredLine line,
        Dictionary<(PdfLogicalElementKind Kind, long BaselineY, long XStart, string Text), Queue<PdfLogicalTextBlock>> textBlockLookup,
        LogicalTextBlockSourceIndex textBlockSourceIndex,
        PdfLogicalElementKind kind) {
        var key = (kind, BitConverter.DoubleToInt64Bits(line.Y), BitConverter.DoubleToInt64Bits(line.XStart), line.Text.Trim());
        return textBlockLookup.TryGetValue(key, out Queue<PdfLogicalTextBlock>? blocks) && blocks.Count > 0
            ? blocks.Dequeue()
            : textBlockSourceIndex.Find(line, kind);
    }

    private static (long BaselineY, long XStart, string Text) CreateStructuredLineKey(PdfStructuredLine line) =>
        (BitConverter.DoubleToInt64Bits(line.Y), BitConverter.DoubleToInt64Bits(line.XStart), line.Text.Trim());

    private sealed class LogicalTableSourceIndex {
        private readonly PdfRunSet _sourceRuns;
        private readonly HashSet<(PdfLogicalContentSourceKind SourceKind, long Baseline, long XStart, string Text)> _sourceLines;

        private LogicalTableSourceIndex(PdfRunSet sourceRuns, int sourceLineCount) {
            _sourceRuns = sourceRuns;
#if NET5_0_OR_GREATER
            _sourceLines = new(sourceLineCount);
#else
            _sourceLines = new();
#endif
        }

        internal static LogicalTableSourceIndex Create(
            List<PdfStructuredTable>? structuredTables,
            IReadOnlyList<PdfUnderstandingTableCandidate>? candidates,
            PdfRunSet? projectedSourceRuns) {
            // The analyzed path already collected candidate runs while splitting mixed lines.
            int sourceLineCount = 0;
            if (candidates is not null) {
                for (int tableIndex = 0; tableIndex < candidates.Count; tableIndex++) sourceLineCount += candidates[tableIndex].SourceLines.Count;
            }
            var index = new LogicalTableSourceIndex(projectedSourceRuns ?? new PdfRunSet(), sourceLineCount);
            if (projectedSourceRuns is null && structuredTables is not null) {
                for (int tableIndex = 0; tableIndex < structuredTables.Count; tableIndex++) {
                    IReadOnlyList<PdfTextSpan> runs = structuredTables[tableIndex].SourceRuns;
                    for (int runIndex = 0; runIndex < runs.Count; runIndex++) index._sourceRuns.Add(runs[runIndex]);
                }
            }
            if (candidates is not null) {
                for (int tableIndex = 0; tableIndex < candidates.Count; tableIndex++) {
                    IReadOnlyList<PdfUnderstandingLine> lines = candidates[tableIndex].SourceLines;
                    for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                        PdfUnderstandingLine line = lines[lineIndex];
                        index._sourceLines.Add((
                            line.SourceKind,
                            GetBucket(line.BaselineY, 0.25D),
                            GetBucket(line.XStart, 0.5D),
                            NormalizeForKindComparison(line.Text)));
                    }
                }
            }
            return index;
        }

        internal bool Contains(PdfStructuredLine line) {
            bool hasSourceRun = false;
            for (int runIndex = 0; runIndex < line.Spans.Count; runIndex++) {
                if (!_sourceRuns.Contains(line.Spans[runIndex])) return false;
                hasSourceRun = true;
            }
            return hasSourceRun || _sourceLines.Contains((
                line.SourceKind,
                GetBucket(line.Y, 0.25D),
                GetBucket(line.XStart, 0.5D),
                NormalizeForKindComparison(line.Text)));
        }

        private static long GetBucket(double value, double width) =>
            checked((long)Math.Round(value / width, MidpointRounding.AwayFromZero));
    }

    private sealed class SemanticElementIndex {
        // Lines by geometry bucket and text: each key holds a chain through _bindings, linked by _nextBinding.
        private readonly Dictionary<(long BaselineBucket, long XBucket, string Text), (int First, int Last)> _byGeometry;
        private readonly List<SemanticLineBinding> _bindings;
        private readonly List<int> _nextBinding;
        private readonly Dictionary<(long BaselineY, long XStart, string Text), PdfUnderstandingSemanticElement> _byExactGeometry;
        private readonly Dictionary<string, TextElements> _byText;
        private readonly PdfSourceRunIndex<PdfUnderstandingSemanticElement> _bySourceRun;

        /// <summary>The first element with a line of some text, and whether another element has one too.</summary>
        private readonly struct TextElements {
            internal TextElements(PdfUnderstandingSemanticElement first, bool shared) {
                First = first;
                Shared = shared;
            }

            internal PdfUnderstandingSemanticElement First { get; }
            internal bool Shared { get; }
        }

        private SemanticElementIndex(
            Dictionary<(long BaselineBucket, long XBucket, string Text), (int First, int Last)> byGeometry,
            List<SemanticLineBinding> bindings,
            List<int> nextBinding,
            Dictionary<(long BaselineY, long XStart, string Text), PdfUnderstandingSemanticElement> byExactGeometry,
            Dictionary<string, TextElements> byText,
            PdfSourceRunIndex<PdfUnderstandingSemanticElement> bySourceRun) {
            _byGeometry = byGeometry;
            _bindings = bindings;
            _nextBinding = nextBinding;
            _byExactGeometry = byExactGeometry;
            _byText = byText;
            _bySourceRun = bySourceRun;
        }

        internal static SemanticElementIndex Create(IReadOnlyList<PdfUnderstandingSemanticElement> elements) {
            int runCount = 0;
            int lineCount = 0;
            for (int elementIndex = 0; elementIndex < elements.Count; elementIndex++) {
                IReadOnlyList<PdfUnderstandingLine> lines = elements[elementIndex].Region.Lines;
                lineCount += lines.Count;
                for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                    IReadOnlyList<PdfUnderstandingWord> words = lines[lineIndex].Words;
                    for (int wordIndex = 0; wordIndex < words.Count; wordIndex++) runCount += words[wordIndex].SourceRuns.Count;
                }
            }
            var byGeometry = new Dictionary<(long BaselineBucket, long XBucket, string Text), (int First, int Last)>(lineCount);
            var bindings = new List<SemanticLineBinding>(lineCount);
            var nextBinding = new List<int>(lineCount);
            var byExactGeometry = new Dictionary<(long BaselineY, long XStart, string Text), PdfUnderstandingSemanticElement>(lineCount);
            var byText = new Dictionary<string, TextElements>(lineCount, StringComparer.Ordinal);
            var bySourceRun = new PdfSourceRunIndex<PdfUnderstandingSemanticElement>(runCount);
            for (int elementIndex = 0; elementIndex < elements.Count; elementIndex++) {
                PdfUnderstandingSemanticElement element = elements[elementIndex];
                for (int lineIndex = 0; lineIndex < element.Region.Lines.Count; lineIndex++) {
                    PdfUnderstandingLine line = element.Region.Lines[lineIndex];
                    string text = NormalizeForKindComparison(line.Text);
                    var key = (GetSemanticBucket(line.BaselineY, 0.25D), GetSemanticBucket(line.XStart, 0.5D), text);
                    int binding = bindings.Count;
                    bindings.Add(new SemanticLineBinding(element, line.BaselineY, line.XStart));
                    nextBinding.Add(-1);
                    if (byGeometry.TryGetValue(key, out (int First, int Last) chain)) {
                        nextBinding[chain.Last] = binding;
                        byGeometry[key] = (chain.First, binding);
                    } else {
                        byGeometry.Add(key, (binding, binding));
                    }
                    var exactKey = (BitConverter.DoubleToInt64Bits(line.BaselineY), BitConverter.DoubleToInt64Bits(line.XStart), text);
                    if (!byExactGeometry.TryGetValue(exactKey, out PdfUnderstandingSemanticElement? currentBest) ||
                        IsBetterSemanticElement(element, currentBest)) {
                        byExactGeometry[exactKey] = element;
                    }
                    if (!byText.TryGetValue(text, out TextElements textElements)) {
                        byText.Add(text, new TextElements(element, shared: false));
                    } else if (!textElements.Shared && !ReferenceEquals(textElements.First, element)) {
                        byText[text] = new TextElements(textElements.First, shared: true);
                    }
                    for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                        IReadOnlyList<PdfTextSpan> sourceRuns = line.Words[wordIndex].SourceRuns;
                        for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                            bySourceRun.Add(sourceRuns[runIndex], element);
                        }
                    }
                }
            }
            return new SemanticElementIndex(byGeometry, bindings, nextBinding, byExactGeometry, byText, bySourceRun);
        }

        internal PdfUnderstandingSemanticElement? Find(
            double baselineY,
            double xStart,
            string text,
            IReadOnlyList<PdfTextSpan>? sourceRuns = null) {
            string normalized = NormalizeForKindComparison(text);
            var exactKey = (BitConverter.DoubleToInt64Bits(baselineY), BitConverter.DoubleToInt64Bits(xStart), normalized);
            if (_byExactGeometry.TryGetValue(exactKey, out PdfUnderstandingSemanticElement? exactElement)) return exactElement;
            long baselineBucket = GetSemanticBucket(baselineY, 0.25D);
            long xBucket = GetSemanticBucket(xStart, 0.5D);
            HashSet<PdfUnderstandingSemanticElement>? exact = null;
            for (long baselineOffset = -1; baselineOffset <= 1; baselineOffset++) {
                for (long xOffset = -1; xOffset <= 1; xOffset++) {
                    if (!_byGeometry.TryGetValue(
                            (baselineBucket + baselineOffset, xBucket + xOffset, normalized),
                            out (int First, int Last) chain)) continue;
                    for (int bindingIndex = chain.First; bindingIndex >= 0; bindingIndex = _nextBinding[bindingIndex]) {
                        SemanticLineBinding binding = _bindings[bindingIndex];
                        if (Math.Abs(binding.BaselineY - baselineY) <= 0.25D &&
                            Math.Abs(binding.XStart - xStart) <= 0.5D) {
                            (exact ??= new HashSet<PdfUnderstandingSemanticElement>()).Add(binding.Element);
                        }
                    }
                }
            }
            if (exact is not null) return SelectBestSemanticElement(exact);
            if (sourceRuns is not null && sourceRuns.Count > 0) {
                var sourceMatches = new HashSet<PdfUnderstandingSemanticElement>();
                for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                    if (_bySourceRun.TryGet(sourceRuns[runIndex], out PdfUnderstandingSemanticElement? runElement,
                            out HashSet<PdfUnderstandingSemanticElement>? runElements)) {
                        if (runElements is not null) sourceMatches.UnionWith(runElements);
                        else sourceMatches.Add(runElement!);
                    }
                }
                if (sourceMatches.Count > 0) return SelectBestSemanticElement(sourceMatches);
            }
            return _byText.TryGetValue(normalized, out TextElements textMatches) && !textMatches.Shared
                ? textMatches.First
                : null;
        }

        private static bool IsBetterSemanticElement(
            PdfUnderstandingSemanticElement candidate,
            PdfUnderstandingSemanticElement current) =>
            HasExplicitStructuralEvidence(candidate) != HasExplicitStructuralEvidence(current)
                ? HasExplicitStructuralEvidence(candidate)
                : candidate.Region.Lines.Count != current.Region.Lines.Count
                    ? candidate.Region.Lines.Count < current.Region.Lines.Count
                    : candidate.Confidence > current.Confidence;

        private static long GetSemanticBucket(double value, double width) {
            if (double.IsNaN(value)) return 0L;
            double bucket = Math.Floor(value / width);
            if (bucket <= long.MinValue) return long.MinValue + 1;
            if (bucket >= long.MaxValue) return long.MaxValue - 1;
            return (long)bucket;
        }
    }

    private sealed class LogicalTextBlockSourceIndex {
        private readonly PdfSourceRunIndex<PdfLogicalTextBlock> _bySourceRun;

        private LogicalTextBlockSourceIndex(PdfSourceRunIndex<PdfLogicalTextBlock> bySourceRun) {
            _bySourceRun = bySourceRun;
        }

        internal static LogicalTextBlockSourceIndex Create(List<PdfLogicalTextBlock> textBlocks) {
            int runCount = 0;
            for (int blockIndex = 0; blockIndex < textBlocks.Count; blockIndex++) runCount += textBlocks[blockIndex].Spans.Count;
            var bySourceRun = new PdfSourceRunIndex<PdfLogicalTextBlock>(runCount);
            for (int blockIndex = 0; blockIndex < textBlocks.Count; blockIndex++) {
                PdfLogicalTextBlock block = textBlocks[blockIndex];
                for (int runIndex = 0; runIndex < block.Spans.Count; runIndex++) {
                    bySourceRun.Add(block.Spans[runIndex], block);
                }
            }
            return new LogicalTextBlockSourceIndex(bySourceRun);
        }

        internal PdfLogicalTextBlock? Find(PdfStructuredLine line, PdfLogicalElementKind kind) {
            var matches = new Dictionary<PdfLogicalTextBlock, int>();
            for (int runIndex = 0; runIndex < line.Spans.Count; runIndex++) {
                if (!_bySourceRun.TryGet(line.Spans[runIndex], out PdfLogicalTextBlock? single, out HashSet<PdfLogicalTextBlock>? blocks)) continue;
                if (blocks is null) {
                    Count(single!);
                    continue;
                }
                foreach (PdfLogicalTextBlock block in blocks) Count(block);
            }
            return matches
                .OrderByDescending(static pair => pair.Value)
                .ThenBy(pair => Math.Abs(pair.Key.BaselineY - line.Y))
                .ThenBy(pair => Math.Abs(pair.Key.XStart - line.XStart))
                .Select(static pair => pair.Key)
                .FirstOrDefault();

            void Count(PdfLogicalTextBlock block) {
                if (block.Kind != kind) return;
                matches[block] = matches.TryGetValue(block, out int count) ? count + 1 : 1;
            }
        }
    }

    private readonly struct SemanticLineBinding {
        internal SemanticLineBinding(PdfUnderstandingSemanticElement element, double baselineY, double xStart) {
            Element = element;
            BaselineY = baselineY;
            XStart = xStart;
        }

        internal PdfUnderstandingSemanticElement Element { get; }
        internal double BaselineY { get; }
        internal double XStart { get; }
    }

    private static string NormalizeForKindComparison(string text) {
        if (string.IsNullOrWhiteSpace(text)) {
            return string.Empty;
        }

        int firstWhiteSpace = 0;
        while (firstWhiteSpace < text.Length && !char.IsWhiteSpace(text[firstWhiteSpace])) firstWhiteSpace++;
        if (firstWhiteSpace == text.Length) return text;

        // The text without its white space, built in a pooled buffer.
        char[] buffer = System.Buffers.ArrayPool<char>.Shared.Rent(text.Length);
        try {
            text.CopyTo(0, buffer, 0, firstWhiteSpace);
            int length = firstWhiteSpace;
            for (int i = firstWhiteSpace; i < text.Length; i++) {
                if (!char.IsWhiteSpace(text[i])) buffer[length++] = text[i];
            }
            return new string(buffer, 0, length);
        } finally {
            System.Buffers.ArrayPool<char>.Shared.Return(buffer);
        }
    }

    internal static IReadOnlyList<PdfImagePlacement> MatchImagePlacements(PdfExtractedImage image, IReadOnlyList<PdfImagePlacement> placements) {
        if (placements.Count == 0) {
            return Array.Empty<PdfImagePlacement>();
        }

        var result = new List<PdfImagePlacement>();
        for (int i = 0; i < placements.Count; i++) {
            PdfImagePlacement placement = placements[i];
            if (placement.PageNumber == image.PageNumber &&
                placement.ObjectNumber == image.ObjectNumber &&
                (image.ObjectNumber > 0 || placement.DirectStreamIdentity == image.DirectStreamIdentity) &&
                string.Equals(placement.ResourceName, image.ResourceName, StringComparison.Ordinal)) {
                result.Add(placement);
            }
        }

        if (result.Count == 0) return Array.Empty<PdfImagePlacement>();

        // A resource can be extracted more than once for distinct active paint states.
        // Keep each variant with the invocation that produced it.
        List<PdfImagePlacement> matchingVariant = result.Where(placement =>
            placement.RenderingIntent == image.RenderingIntent &&
            (!image.IsImageMask || placement.ImageMaskColor.Equals(image.ImageMaskColor))).ToList();
        return matchingVariant.Count > 0 ? matchingVariant.AsReadOnly() : result.AsReadOnly();
    }
}

/// <summary>Visible vector primitive counts of one source page.</summary>
internal readonly struct PdfLogicalVisualPrimitiveCounts {
    internal PdfLogicalVisualPrimitiveCounts(int total, int unrepresented, bool available) {
        Total = total;
        Unrepresented = unrepresented;
        Available = available;
    }

    internal int Total { get; }

    /// <summary>Primitives not explained by a detected table border.</summary>
    internal int Unrepresented { get; }

    /// <summary>False when visual inspection was not requested or could not certify the counts.</summary>
    internal bool Available { get; }
}
