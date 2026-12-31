using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>Document-wide evidence fusion for the canonical semantic page analyses.</summary>
internal static partial class PdfDocumentSemanticEnricher {
    internal static IReadOnlyList<PdfUnderstandingPageResult> Enrich(
        PdfReadDocument document,
        int[] pageNumbers,
        IReadOnlyList<PdfUnderstandingPageResult> pages,
        PdfTextLayoutOptions layout,
        int maxElementsPerPage,
        long maxWorkUnits,
        bool inferTableHeaderFromColumnTypes,
        CancellationToken cancellationToken,
        TaggedTableReads? taggedTableReads = null) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(pageNumbers, nameof(pageNumbers));
        Guard.NotNull(pages, nameof(pages));
        if (pageNumbers.Length != pages.Count) {
            throw new ArgumentException("Semantic page count must match the selected page count.", nameof(pages));
        }
        if (pages.Count == 0) return pages;
        var workBudget = new PdfUnderstandingWorkBudget(maxWorkUnits, cancellationToken, nameof(PdfUnderstandingPipelineOptions.MaxDocumentWorkUnits));

        List<PdfUnderstandingSemanticElement>[] elements = pages
            .Select(static page => page.Elements.ToList())
            .ToArray();
        IReadOnlyList<PdfUnderstandingTableCandidate>[] tableCandidates = pages
            .Select(static page => page.TableCandidates)
            .ToArray();
        IReadOnlyList<PdfUnderstandingImageRegion>[] imageRegions = pages
            .Select(static page => page.ImageRegions)
            .ToArray();
        ApplyRepeatedPageEdgeEvidence(document, pageNumbers, pages, elements, tableCandidates, workBudget);
        EnsureElementLimits(elements, maxElementsPerPage);
        ApplyOutlineEvidence(document.Bookmarks, pages, elements, workBudget);
        EnsureElementLimits(elements, maxElementsPerPage);
        TaggedStructureGraph? taggedGraph = taggedTableReads?.Graph ?? BuildTaggedStructureGraph(document, workBudget);
        TaggedContentRoleIndex? taggedRoles;
        if (taggedTableReads is { RolesBuilt: true }) {
            // Taking tables from tags built this index from the same graph. Charge the work it took, as building it again would.
            if (taggedTableReads.RolesWork > 0) workBudget.Consume(taggedTableReads.RolesWork);
            taggedRoles = taggedTableReads.Roles as TaggedContentRoleIndex;
        } else {
            taggedRoles = BuildTaggedContentRoleIndex(document, taggedGraph, workBudget);
        }
        TaggedFigureCaptionIndex? taggedFigureCaptions = imageRegions.Any(static regions => regions.Count > 0)
            ? BuildTaggedFigureCaptionIndex(document, taggedGraph, workBudget)
            : null;
        var taggedTableDiagnostics = new List<PdfTaggedTableDiagnostic>?[pages.Count];
        ApplyTaggedTableEvidence(
            document,
            pageNumbers,
            pages,
            tableCandidates,
            taggedGraph,
            taggedRoles,
            maxElementsPerPage,
            taggedTableDiagnostics,
            workBudget,
            inferTableHeaderFromColumnTypes,
            taggedTableReads);
        TaggedNoteIndex? taggedNotes = BuildTaggedNoteIndex(document, taggedGraph, pages, workBudget);
        ApplyTaggedStructureEvidence(document, pageNumbers, pages, elements, taggedRoles, taggedNotes, workBudget);
        ApplyTaggedTableHeaderEvidence(document, pageNumbers, tableCandidates, taggedRoles, workBudget);
        ApplyTaggedImageEvidence(document, pageNumbers, imageRegions, taggedRoles, workBudget);
        ApplyTaggedFigureCaptionEvidence(document, pageNumbers, imageRegions, elements, taggedFigureCaptions, workBudget);
        EnsureElementLimits(elements, maxElementsPerPage);
        List<PdfTaggedNoteSource>?[] pageNotes = ApplyPageNoteEvidence(
            document, pageNumbers, pages, elements, tableCandidates, taggedNotes, taggedRoles, workBudget);
        ApplyHeadingFontTierEvidence(elements, workBudget);

        IReadOnlyList<PdfContentsEntrySource>[] contentsEntries = BuildContentsSources(
            document, pageNumbers, pages, elements, tableCandidates, taggedRoles, maxElementsPerPage, workBudget);

        Dictionary<int, Dictionary<int, int>?>? paragraphStories =
            !layout.ForceSingleColumn && layout.ReadingDirection == PdfReadingDirection.Auto
                ? IndexTaggedParagraphStories(document, taggedGraph, workBudget)
                : null;
        PdfLineBreakWords? lineBreakWords = PdfLineBreakWords.Read(elements, tableCandidates, workBudget);
        var result = new PdfUnderstandingPageResult[pages.Count];
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            workBudget.Consume();
            PdfUnderstandingPageResult page = pages[pageIndex];
            List<PdfUnderstandingSemanticElement>? taggedStory = !page.RestrictLogicalProjectionToReadingOrder &&
                tableCandidates[pageIndex].Count == 0 &&
                paragraphStories is not null && paragraphStories.TryGetValue(pageNumbers[pageIndex], out var paragraphOwners) &&
                paragraphOwners is not null &&
                elements[pageIndex].All(static element => element.Kind == PdfUnderstandingSemanticKind.Paragraph)
                ? BuildTaggedParagraphStory(document.Pages[pageNumbers[pageIndex] - 1], page, paragraphOwners,
                    maxElementsPerPage, workBudget)
                : null;
            if (taggedStory is not null) elements[pageIndex] = taggedStory;
            PdfUnderstandingRegion[] canonicalRegions = elements[pageIndex]
                .Select(static element => element.Region)
                .ToArray();
            bool regionsChanged = canonicalRegions.Length != page.ReadingOrder.Count;
            for (int regionIndex = 0; !regionsChanged && regionIndex < canonicalRegions.Length; regionIndex++) {
                workBudget.Consume();
                regionsChanged = !ReferenceEquals(canonicalRegions[regionIndex], page.ReadingOrder[regionIndex]);
            }
            IReadOnlyList<PdfUnderstandingRegion> regions = regionsChanged
                ? Array.AsReadOnly(canonicalRegions)
                : page.Regions;
            IReadOnlyList<PdfUnderstandingRegion> readingOrder = regionsChanged
                ? regions
                : page.ReadingOrder;
            IReadOnlyList<PdfReadingOrderEvidence> readingOrderEvidence = taggedStory is not null
                ? Array.AsReadOnly(canonicalRegions.Select(static (region, index) =>
                    new PdfReadingOrderEvidence(index, region, region.Confidence, region.Evidence)).ToArray())
                : regionsChanged
                    ? BuildReadingOrderEvidence(page.ReadingOrderEvidence, canonicalRegions, workBudget)
                    : page.ReadingOrderEvidence;
            result[pageIndex] = new PdfUnderstandingPageResult(
                page.PageNumber,
                page.DecodedRuns,
                page.Words,
                page.Lines,
                regions,
                readingOrder,
                readingOrderEvidence,
                elements[pageIndex].AsReadOnly(),
                page.Trace,
                page.ConsumeWork,
                page.CancellationCheck,
                page.CompleteOperation,
                taggedStory is null ? page.LogicalProjectionLines : null,
                page.RestrictLogicalProjectionToReadingOrder,
                tableCandidates[pageIndex],
                page.ImagePlacements,
                RemapImageCaptions(imageRegions[pageIndex], elements[pageIndex]),
                page.MaxWorkUnitsPerPage,
                BuildTaggedListSources(document.Pages[pageNumbers[pageIndex] - 1], page, taggedRoles, maxElementsPerPage, workBudget), page.TextDecodingDiagnostics,
                contentsEntries[pageIndex]) {
                TaggedTableDiagnostics = taggedTableDiagnostics[pageIndex] is { } pageDiagnostics
                    ? pageDiagnostics.AsReadOnly()
                    : page.TaggedTableDiagnostics,
                LineBreakWords = lineBreakWords,
                TaggedNotes = pageNotes[pageIndex] ?? (IReadOnlyList<PdfTaggedNoteSource>)Array.Empty<PdfTaggedNoteSource>()
            };
        }
        return Array.AsReadOnly(result);
    }

    private static IReadOnlyList<PdfUnderstandingImageRegion> RemapImageCaptions(
        IReadOnlyList<PdfUnderstandingImageRegion> imageRegions,
        List<PdfUnderstandingSemanticElement> elements) {
        if (imageRegions.Count == 0) return imageRegions;
        var semanticByRegion = new Dictionary<PdfUnderstandingRegion, PdfUnderstandingSemanticElement>();
        for (int index = 0; index < elements.Count; index++) semanticByRegion[elements[index].Region] = elements[index];
        var result = new PdfUnderstandingImageRegion[imageRegions.Count];
        for (int index = 0; index < imageRegions.Count; index++) {
            PdfUnderstandingImageRegion imageRegion = imageRegions[index];
            PdfUnderstandingSemanticElement? caption = imageRegion.Caption;
            bool captionRejected = false;
            if (caption is not null) {
                if (semanticByRegion.TryGetValue(caption.Region, out PdfUnderstandingSemanticElement? enriched) &&
                    enriched.Kind == PdfUnderstandingSemanticKind.Caption) {
                    caption = enriched;
                } else {
                    caption = null;
                    captionRejected = true;
                }
            }
            IReadOnlyList<PdfInferenceEvidence> evidence = captionRejected
                ? imageRegion.Evidence.Where(static item =>
                    !string.Equals(item.Code, "image-region-caption-proximity", StringComparison.Ordinal) &&
                    !string.Equals(item.Code, "image-region-paint-order", StringComparison.Ordinal)).ToArray()
                : imageRegion.Evidence;
            bool taggedFigure = evidence.Any(static item =>
                string.Equals(item.Code, "image-region-tagged-figure", StringComparison.Ordinal));
            double confidence = captionRejected && !taggedFigure
                ? Math.Min(imageRegion.Confidence, imageRegion.Placement.MarkedContentId.HasValue ? 0.9D : 0.75D)
                : imageRegion.Confidence;
            result[index] = new PdfUnderstandingImageRegion(
                imageRegion.Placement,
                caption,
                confidence,
                evidence,
                imageRegion.IsFigure && (!captionRejected || taggedFigure),
                imageRegion.AltText);
        }
        return Array.AsReadOnly(result);
    }

    private static void EnsureElementLimits(
        IReadOnlyList<PdfUnderstandingSemanticElement>[] elements,
        int maximum) {
        for (int pageIndex = 0; pageIndex < elements.Length; pageIndex++) {
            int actual = elements[pageIndex].Count;
            if (actual > maximum) {
                throw PdfReadLimit.Exceeded(nameof(PdfUnderstandingPipelineOptions.MaxRegionsPerPage), maximum, actual);
            }
        }
    }

    // How far the left side of running text can differ between pages, as a part of the page width.
    private const double MaximumPageEdgeShift = 0.08D;

    // Headers and footers settle in one to three rounds. Each round reads all the text at the page edges.
    private const int MaximumOutermostRounds = 8;

    private static void ApplyRepeatedPageEdgeEvidence(
        PdfReadDocument document,
        int[] pageNumbers,
        IReadOnlyList<PdfUnderstandingPageResult> pages,
        List<PdfUnderstandingSemanticElement>[] elements,
        IReadOnlyList<PdfUnderstandingTableCandidate>[] tableCandidates,
        PdfUnderstandingWorkBudget workBudget) {
        var candidates = new List<PageEdgeCandidate>();
        var numbers = new List<PageEdgeCandidate>();
        int uniquePageCount = pageNumbers.Distinct().Count();
        (double textTop, double textBottom) = GetTextEdges(document, pageNumbers, elements, workBudget);
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfReadPage readPage = document.Pages[pageNumbers[pageIndex] - 1];
            (double width, double height) = readPage.GetInteractionPageSize();
            if (width <= 0D || height <= 0D) continue;
            for (int elementIndex = 0; elementIndex < elements[pageIndex].Count; elementIndex++) {
                workBudget.Consume();
                PdfUnderstandingSemanticElement element = elements[pageIndex][elementIndex];
                // A page number between dashes or a numbered title reads like a list item.
                bool canRun = element.Kind is PdfUnderstandingSemanticKind.Paragraph or
                    PdfUnderstandingSemanticKind.ListItem or
                    PdfUnderstandingSemanticKind.Heading or
                    PdfUnderstandingSemanticKind.Unknown or
                    PdfUnderstandingSemanticKind.Header or
                    PdfUnderstandingSemanticKind.Footer or
                    PdfUnderstandingSemanticKind.Footnote ||
                    element.Kind == PdfUnderstandingSemanticKind.Table && uniquePageCount >= MinimumPagesOfRunningTable &&
                    element.Region.Text.Length <= PdfTextSimilarity.MaximumSignatureLength &&
                    FindAlignedTextTable(tableCandidates[pageIndex], element.Region, workBudget) is not null;
                PdfUnderstandingRegion region = element.Region;
                PdfVisualBounds visual = readPage.TransformBoundsToVisual(
                    region.XStart,
                    region.YBottom,
                    region.XEnd,
                    region.YTop);
                // A small text area on a large sheet has its running text further inside.
                double headerBandBottom = height * Math.Max(0.15D, textTop + 0.04D);
                double footerBandTop = height * Math.Min(0.85D, textBottom - 0.04D);
                PageEdge edge = visual.Top <= headerBandBottom && visual.Bottom <= headerBandBottom
                    ? PageEdge.Header
                    : visual.Top >= footerBandTop && visual.Bottom >= footerBandTop
                        ? PageEdge.Footer
                        : PageEdge.None;
                if (edge == PageEdge.None) continue;
                string signature = PdfTextSimilarity.NormalizeSignature(region.Text);
                if (signature.Length == 0) continue;
                var candidate = new PageEdgeCandidate(
                    pageIndex,
                    elementIndex,
                    pageNumbers[pageIndex],
                    edge,
                    signature,
                    PdfTextSimilarity.NormalizeSignaturePreservingDigits(region.Text),
                    canRun,
                    element.Kind == PdfUnderstandingSemanticKind.Heading,
                    element.Kind == PdfUnderstandingSemanticKind.Table,
                    visual.Top,
                    visual.Bottom,
                    visual.Left / width,
                    Math.Max(0D, visual.Width) / width);
                (canRun && (visual.Bottom <= height * 0.15D || visual.Top >= height * 0.85D) && PdfTextSimilarity.IsPageNumberText(region.Text) ? numbers : candidates).Add(candidate);
            }
        }
        AcceptPageNumbers(numbers, candidates, elements, workBudget);
        if (candidates.Count < 2) return;

        var minimumPages = new RunningPages(pageNumbers.Distinct().ToArray());
        bool[] outermost = FindOutermostPageEdgeCandidates(candidates, minimumPages, workBudget);
        bool[] repeated = FindRepeatedPageEdgeCandidates(candidates,
            candidates.Select((candidate, index) => outermost[index] && candidate.CanRun).ToArray(), minimumPages, workBudget);
        // A small table on two pages can be on two copies of one page.
        bool[] repeatedTables = minimumPages.Most >= MinimumPagesOfRunningTable || !candidates.Any(static candidate => candidate.IsTable) ? repeated : FindRepeatedPageEdgeCandidates(candidates,
            candidates.Select((candidate, index) => outermost[index] && candidate.CanRun).ToArray(), new RunningPages(MinimumPagesOfRunningTable), workBudget);
        for (int candidateIndex = 0; candidateIndex < candidates.Count; candidateIndex++) {
            PageEdgeCandidate candidate = candidates[candidateIndex];
            if (!(candidate.IsTable ? repeatedTables : repeated)[candidateIndex]) continue;
            PdfUnderstandingSemanticElement current = elements[candidate.PageIndex][candidate.ElementIndex];
            PdfUnderstandingSemanticKind kind = candidate.Edge == PageEdge.Header
                ? PdfUnderstandingSemanticKind.Header
                : PdfUnderstandingSemanticKind.Footer;
            if (current.Kind == PdfUnderstandingSemanticKind.Table) {
                PdfUnderstandingTableCandidate? running = FindAlignedTextTable(tableCandidates[candidate.PageIndex], current.Region, workBudget);
                tableCandidates[candidate.PageIndex] = tableCandidates[candidate.PageIndex].Where(table => !ReferenceEquals(table, running)).ToArray();
            }
            elements[candidate.PageIndex][candidate.ElementIndex] = WithEvidence(
                current,
                kind,
                Math.Max(current.Confidence, 0.94D),
                new PdfInferenceEvidence(
                    candidate.Edge == PageEdge.Header ? "semantic-repeated-header" : "semantic-repeated-footer",
                    "Text at the page edge repeats across document pages, with nothing but its page or chapter numbers changing.",
                    0.95D));
        }
    }

    /// <summary>
    /// A page number at the page edge is running content even on a single page, and its digits change from page to page, so
    /// it never forms a repeated signature. Several numbers at different heights, such as the scale of a chart, are page
    /// numbers only when they count on with the pages.
    /// </summary>
    private static void AcceptPageNumbers(List<PageEdgeCandidate> numbers, List<PageEdgeCandidate> candidates,
        List<PdfUnderstandingSemanticElement>[] elements, PdfUnderstandingWorkBudget workBudget) {
        var pagesByOffset = new Dictionary<(PageEdge Edge, decimal Offset), HashSet<int>>();
        foreach (PageEdgeCandidate number in numbers) {
            workBudget.Consume();
            if (!pagesByOffset.TryGetValue(Offset(number), out HashSet<int>? pages)) pagesByOffset.Add(Offset(number), pages = new HashSet<int>());
            pages.Add(number.PageNumber);
        }
        var places = new Dictionary<(int PageIndex, PageEdge Edge), (PageEdgeCandidate First, bool HasSeveral, int MostPages)>();
        foreach (PageEdgeCandidate number in numbers) {
            workBudget.Consume();
            int pages = pagesByOffset[Offset(number)].Count;
            if (!places.TryGetValue((number.PageIndex, number.Edge), out (PageEdgeCandidate First, bool HasSeveral, int MostPages) place)) place = (number, false, 0);
            bool sameHeight = number.Top < place.First.Bottom && number.Bottom > place.First.Top;
            places[(number.PageIndex, number.Edge)] = (place.First, place.HasSeveral || !sameHeight && number.ExactSignature != place.First.ExactSignature, Math.Max(place.MostPages, pages));
        }

        foreach (PageEdgeCandidate number in numbers) {
            workBudget.Consume();
            (PageEdgeCandidate first, bool hasSeveral, int mostPages) = places[(number.PageIndex, number.Edge)];
            // The number that counts on with the pages is the page number, at whichever edge it is. Otherwise, one number at each
            // edge can be the ends of a scale, while several at the other edge say nothing about a single one here.
            if (places.TryGetValue((number.PageIndex, number.Edge == PageEdge.Header ? PageEdge.Footer : PageEdge.Header), out var opposite) &&
                (opposite.MostPages >= 2 || !opposite.HasSeveral && opposite.First.ExactSignature != first.ExactSignature)) {
                hasSeveral = true;
                mostPages = Math.Max(mostPages, opposite.MostPages);
            }
            if (hasSeveral && (mostPages < 2 || pagesByOffset[Offset(number)].Count < mostPages)) {
                candidates.Add(number);
                continue;
            }
            PdfUnderstandingSemanticElement element = elements[number.PageIndex][number.ElementIndex];
            elements[number.PageIndex][number.ElementIndex] = WithEvidence(
                element,
                number.Edge == PageEdge.Header ? PdfUnderstandingSemanticKind.Header : PdfUnderstandingSemanticKind.Footer,
                Math.Max(element.Confidence, 0.9D),
                new PdfInferenceEvidence(
                    "semantic-page-number",
                    "A short page-number pattern sits in the page header or footer band.",
                    0.9D));
        }

        static (PageEdge Edge, decimal Offset) Offset(PageEdgeCandidate number) =>
            (number.Edge, ReadNumbers(number.ExactSignature).FirstOrDefault() - number.PageNumber);
    }

    /// <summary>Where the text of the document starts and ends on its pages, as parts of the page height.</summary>
    private static (double Top, double Bottom) GetTextEdges(PdfReadDocument document, int[] pageNumbers,
        List<PdfUnderstandingSemanticElement>[] elements, PdfUnderstandingWorkBudget workBudget) {
        double top = 1D, bottom = 0D;
        for (int pageIndex = 0; pageIndex < elements.Length; pageIndex++) {
            PdfReadPage page = document.Pages[pageNumbers[pageIndex] - 1];
            double height = page.GetInteractionPageSize().Height;
            if (height <= 0D) continue;
            foreach (PdfUnderstandingSemanticElement element in elements[pageIndex]) {
                workBudget.Consume();
                PdfVisualBounds visual = page.TransformBoundsToVisual(element.Region.XStart, element.Region.YBottom, element.Region.XEnd, element.Region.YTop);
                top = Math.Min(top, visual.Top / height);
                bottom = Math.Max(bottom, visual.Bottom / height);
            }
        }
        // Text that keeps to the middle of the sheet has no edges to speak of.
        return (Math.Min(top, 0.3D), Math.Max(bottom, 0.7D));
    }

    private const int MinimumPagesOfRunningTable = 3;

    /// <summary>
    /// The pages a text has to stand on to run through the document: half of all pages, or half of the left or of the
    /// right pages when it stands on that side only, as the title of a book and the name of its chapter do.
    /// </summary>
    private readonly struct RunningPages {
        private readonly int _oddPages, _evenPages;

        internal RunningPages(int most) => (Most, _oddPages, _evenPages) = (most, int.MaxValue, int.MaxValue);

        internal RunningPages(int[] pageNumbers) {
            Most = Math.Max(2, (pageNumbers.Length + 1) / 2);
            int odd = pageNumbers.Count(static page => (page & 1) == 1);
            _oddPages = Math.Max(3, (odd + 1) / 2);
            _evenPages = Math.Max(3, (pageNumbers.Length - odd + 1) / 2);
        }

        internal int Most { get; }

        internal bool AreEnough(HashSet<int> pages) {
            if (pages.Count >= Most) return true;
            int odd = pages.Count(static page => (page & 1) == 1);
            return odd == 0 && pages.Count >= _evenPages || odd == pages.Count && odd >= _oddPages;
        }
    }

    /// <summary>The table read from this region by the alignment of its text alone, without rules or tags.</summary>
    private static PdfUnderstandingTableCandidate? FindAlignedTextTable(IReadOnlyList<PdfUnderstandingTableCandidate> tables,
        PdfUnderstandingRegion region, PdfUnderstandingWorkBudget workBudget) {
        foreach (PdfUnderstandingTableCandidate table in tables) {
            workBudget.Consume();
            if (table.TaggedSegment is null && table.DetectionKind is not (null or "leaders" or "closed-ruling-cells" or "ruling-lattice") &&
                !table.Evidence.Any(static evidence => evidence.Code == "table-closed-ruling-grid") && table.SourceLines.Contains(region.Lines[0])) return table;
        }
        return null;
    }

    /// <summary>
    /// Finds the text with nothing but running text between it and the edge of its page. Text that appears once there,
    /// such as the heading a page starts with, is body content, and what lies on the inner side of it is too.
    /// </summary>
    private static bool[] FindOutermostPageEdgeCandidates(IReadOnlyList<PageEdgeCandidate> candidates, RunningPages minimumPages, PdfUnderstandingWorkBudget workBudget) {
        bool[] outermost = Enumerable.Repeat(true, candidates.Count).ToArray();
        var body = new Dictionary<(int PageIndex, PageEdge Edge), double>();
        bool changed = true;
        for (int round = 1; changed && round <= MaximumOutermostRounds; round++) {
            changed = false;
            // Two pages are enough here: a chapter name does not run over most pages, but it is no body content either.
            // Text that is still undecided in the last round is body content unless it runs over most pages.
            bool[] repeated = FindRepeatedPageEdgeCandidates(candidates,
                candidates.Select((candidate, index) => outermost[index] && candidate.CanRun).ToArray(),
                round < MaximumOutermostRounds ? new RunningPages(2) : minimumPages, workBudget);
            for (int index = 0; index < candidates.Count; index++) {
                if (repeated[index]) continue;
                PageEdgeCandidate candidate = candidates[index];
                var key = (candidate.PageIndex, candidate.Edge);
                bool header = candidate.Edge == PageEdge.Header;
                double inner = header ? candidate.Bottom : candidate.Top;
                if (!body.TryGetValue(key, out double nearest) || (header ? inner < nearest : inner > nearest)) body[key] = inner;
            }
            for (int index = 0; index < candidates.Count; index++) {
                workBudget.Consume();
                PageEdgeCandidate candidate = candidates[index];
                if (!outermost[index] || !body.TryGetValue((candidate.PageIndex, candidate.Edge), out double nearest)) continue;
                double middle = (candidate.Top + candidate.Bottom) / 2D;
                if (candidate.Edge == PageEdge.Header ? middle <= nearest : middle >= nearest) continue;
                outermost[index] = false;
                changed = true;
            }
        }
        return outermost;
    }

    /// <summary>
    /// Whether the numbers of otherwise equal texts change as they do in running text: with the page, or with a chapter
    /// that lasts for several pages. Text with several numbers of its own on each page, or a heading with one, is content,
    /// and so is a table with any number that changes otherwise than with the page.
    /// </summary>
    private static bool HasRunningNumbers(IReadOnlyList<PageEdgeCandidate> candidates, List<int> indexes, PdfUnderstandingWorkBudget workBudget) {
        string first = candidates[indexes[0]].ExactSignature;
        if (indexes.TrueForAll(index => candidates[index].ExactSignature == first)) return true;
        bool hasTable = indexes.Exists(index => candidates[index].IsTable);
        bool hasHeading = indexes.Exists(index => candidates[index].IsHeading);
        // A page can be read twice, and can have the same text twice.
        var texts = indexes.Select(index => (candidates[index].PageNumber, Text: candidates[index].ExactSignature)).Distinct().OrderBy(static text => text.PageNumber)
            .Select(static text => (text.PageNumber, Numbers: ReadNumbers(text.Text))).ToList();
        int count = texts[0].Numbers.Count;
        if (texts.Exists(text => text.Numbers.Count != count)) return false;
        bool followsPage = false;
        for (int position = 0; position < count; position++) {
            workBudget.Consume(texts.Count);
            int changes = 0, steps = 0;
            for (int index = 1; index < texts.Count; index++) {
                decimal change = texts[index].Numbers[position] - texts[index - 1].Numbers[position];
                if (change != 0M) changes++;
                if (change == texts[index].PageNumber - texts[index - 1].PageNumber) steps++;
            }
            if (changes == 0 || changes * 2 < texts.Count && !hasTable) continue;
            if (followsPage || hasHeading) return false;
            // The numbering can start again in between.
            if (steps * 2 < texts.Count - 1) return false;
            followsPage = true;
        }
        return true;
    }

    // Texts at the left and at the right of the page can each have numbers of their own.
    private static IEnumerable<List<int>> GroupRunningText(IReadOnlyList<PageEdgeCandidate> candidates, List<int> indexes, PdfUnderstandingWorkBudget workBudget) {
        if (HasRunningNumbers(candidates, indexes, workBudget)) return new[] { indexes };
        var positions = new List<List<int>>();
        foreach (int index in indexes.OrderBy(index => candidates[index].NormalizedLeft)) {
            if (positions.Count == 0 || candidates[index].NormalizedLeft - candidates[positions[positions.Count - 1][0]].NormalizedLeft > MaximumPageEdgeShift) positions.Add(new List<int>());
            positions[positions.Count - 1].Add(index);
        }
        return positions.SelectMany(position => positions.Count > 1 && HasRunningNumbers(candidates, position, workBudget)
            ? new[] { position }
            : position.GroupBy(index => candidates[index].ExactSignature, StringComparer.Ordinal).Select(static group => group.ToList()));
    }

    private static List<decimal> ReadNumbers(string text) {
        var numbers = new List<decimal>();
        bool inNumber = false;
        for (int index = 0; index < text.Length; index++) {
            int digit = CharUnicodeInfo.GetDecimalDigitValue(text, index);
            if (char.IsHighSurrogate(text[index])) index++;
            if (digit < 0) {
                inNumber = false;
                continue;
            }
            if (!inNumber) numbers.Add(0M);
            inNumber = true;
            // Digits beyond those of any page number only have to stay comparable.
            decimal value = numbers[numbers.Count - 1];
            numbers[numbers.Count - 1] = (value > 1_000_000_000_000_000_000M ? value % 1_000_000_000_000_000_000M : value) * 10M + digit;
        }
        return numbers;
    }

    private static bool[] FindRepeatedPageEdgeCandidates(
        IReadOnlyList<PageEdgeCandidate> candidates,
        bool[] considered,
        RunningPages minimumPages,
        PdfUnderstandingWorkBudget workBudget) {
        var bySignature = new Dictionary<PageEdgeSignature, List<int>>();
        for (int candidateIndex = 0; candidateIndex < candidates.Count; candidateIndex++) {
            workBudget.Consume();
            if (!considered[candidateIndex]) continue;
            PageEdgeCandidate candidate = candidates[candidateIndex];
            var key = new PageEdgeSignature(candidate.Edge, candidate.Signature);
            if (!bySignature.TryGetValue(key, out List<int>? indexes)) {
                indexes = new List<int>();
                bySignature.Add(key, indexes);
            }
            indexes.Add(candidateIndex);
        }

        var repeated = new bool[candidates.Count];
        var pages = new HashSet<int>();
        var compatible = new List<PageEdgeGeometryGroup>();
        IEnumerable<List<int>> groups = bySignature.Values.SelectMany(indexes => GroupRunningText(candidates, indexes, workBudget));
        foreach (List<int> signatureIndexes in groups) {
            workBudget.ThrowIfCancellationRequested();
            pages.Clear();
            for (int index = 0; index < signatureIndexes.Count; index++) {
                pages.Add(candidates[signatureIndexes[index]].PageNumber);
            }
            if (!minimumPages.AreEnough(pages)) continue;

            PageEdgeGeometryGroup[] geometryGroups = GroupPageEdgeGeometry(candidates, signatureIndexes, workBudget);
            if (geometryGroups.Length > 1 && HasCompatiblePageEdgeEnvelope(geometryGroups, workBudget)) {
                // Every anchor sees all groups inside this envelope, and the signature's
                // unique-page quorum was already met. Avoid repeating the same page unions.
                for (int index = 0; index < signatureIndexes.Count; index++) {
                    workBudget.Consume();
                    repeated[signatureIndexes[index]] = true;
                }
                continue;
            }
            for (int anchorIndex = 0; anchorIndex < geometryGroups.Length; anchorIndex++) {
                PageEdgeGeometryGroup anchor = geometryGroups[anchorIndex];
                pages.Clear();
                compatible.Clear();
                for (int groupIndex = 0; groupIndex < geometryGroups.Length; groupIndex++) {
                    workBudget.Consume();
                    PageEdgeGeometryGroup candidate = geometryGroups[groupIndex];
                    if (Math.Abs(anchor.NormalizedLeft - candidate.NormalizedLeft) > MaximumPageEdgeShift ||
                        Math.Abs(anchor.NormalizedWidth - candidate.NormalizedWidth) > 0.12D) continue;
                    compatible.Add(candidate);
                    pages.UnionWith(candidate.PageNumbers);
                }
                if (!minimumPages.AreEnough(pages)) continue;
                for (int groupIndex = 0; groupIndex < compatible.Count; groupIndex++) {
                    List<int> indexes = compatible[groupIndex].CandidateIndexes;
                    for (int index = 0; index < indexes.Count; index++) repeated[indexes[index]] = true;
                }
            }
        }
        return repeated;
    }

    private static bool HasCompatiblePageEdgeEnvelope(
        PageEdgeGeometryGroup[] groups,
        PdfUnderstandingWorkBudget workBudget) {
        double minimumLeft = groups[0].NormalizedLeft;
        double maximumLeft = minimumLeft;
        double minimumWidth = groups[0].NormalizedWidth;
        double maximumWidth = minimumWidth;
        for (int index = 0; index < groups.Length; index++) {
            workBudget.Consume();
            PageEdgeGeometryGroup group = groups[index];
            minimumLeft = Math.Min(minimumLeft, group.NormalizedLeft);
            maximumLeft = Math.Max(maximumLeft, group.NormalizedLeft);
            minimumWidth = Math.Min(minimumWidth, group.NormalizedWidth);
            maximumWidth = Math.Max(maximumWidth, group.NormalizedWidth);
            if (maximumLeft - minimumLeft > MaximumPageEdgeShift || maximumWidth - minimumWidth > 0.12D) return false;
        }
        return true;
    }

    private static PageEdgeGeometryGroup[] GroupPageEdgeGeometry(
        IReadOnlyList<PageEdgeCandidate> candidates,
        List<int> indexes,
        PdfUnderstandingWorkBudget workBudget) {
        const double geometryPrecision = 1_000_000D;
        var groups = new Dictionary<PageEdgeGeometryKey, PageEdgeGeometryGroup>();
        for (int index = 0; index < indexes.Count; index++) {
            workBudget.Consume();
            int candidateIndex = indexes[index];
            PageEdgeCandidate candidate = candidates[candidateIndex];
            var key = new PageEdgeGeometryKey(
                checked((long)Math.Round(candidate.NormalizedLeft * geometryPrecision, MidpointRounding.AwayFromZero)),
                checked((long)Math.Round(candidate.NormalizedWidth * geometryPrecision, MidpointRounding.AwayFromZero)));
            if (!groups.TryGetValue(key, out PageEdgeGeometryGroup? group)) {
                group = new PageEdgeGeometryGroup(candidate.NormalizedLeft, candidate.NormalizedWidth);
                groups.Add(key, group);
            }
            group.CandidateIndexes.Add(candidateIndex);
            group.PageNumbers.Add(candidate.PageNumber);
        }
        return groups.Values.ToArray();
    }

    private static void ApplyOutlineEvidence(
        IReadOnlyList<PdfBookmarkItem> outlines,
        IReadOnlyList<PdfUnderstandingPageResult> pages,
        List<PdfUnderstandingSemanticElement>[] elements,
        PdfUnderstandingWorkBudget workBudget) {
        IReadOnlyDictionary<int, IReadOnlyList<PdfBookmarkItem>> outlinesByPage =
            IndexOutlinesByPage(outlines, workBudget);
        if (outlinesByPage.Count == 0) return;
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            if (!outlinesByPage.TryGetValue(pages[pageIndex].PageNumber, out IReadOnlyList<PdfBookmarkItem>? pageOutlines)) continue;
            var usedLines = new HashSet<(long BaselineY, long XStart, string Text)>();
            var normalizedLineText = new Dictionary<PdfUnderstandingLine, string>();
            var normalizedTextScalars = new Dictionary<string, int[]>(StringComparer.Ordinal);
            foreach (PdfBookmarkItem outline in pageOutlines) {
                string outlineText = PdfTextSimilarity.NormalizeSignaturePreservingDigits(outline.Title);
                if (outlineText.Length == 0) continue;
                if (!normalizedTextScalars.TryGetValue(outlineText, out int[]? outlineScalars)) {
                    outlineScalars = PdfTextSimilarity.GetScalars(outlineText);
                    normalizedTextScalars.Add(outlineText, outlineScalars);
                }
                OutlineLineCandidate? candidate = FindOutlineLineCandidate(
                    elements[pageIndex],
                    outline,
                    outlineText,
                    outlineScalars,
                    usedLines,
                    normalizedLineText,
                    normalizedTextScalars,
                    requireExactText: true,
                    workBudget);
                candidate ??= FindOutlineLineCandidate(
                    elements[pageIndex],
                    outline,
                    outlineText,
                    outlineScalars,
                    usedLines,
                    normalizedLineText,
                    normalizedTextScalars,
                    requireExactText: false,
                    workBudget);
                if (candidate is null) continue;

                usedLines.Add(candidate.Key);
                var evidence = new PdfInferenceEvidence(
                    "semantic-outline-heading",
                    "A page-targeted outline title matches this line at outline level " + outline.Level + ".",
                    0.98D);
                if (candidate.Element.Region.Lines.Count == 1) {
                    elements[pageIndex][candidate.ElementIndex] = WithEvidence(
                        candidate.Element,
                        PdfUnderstandingSemanticKind.Heading,
                        Math.Max(candidate.Element.Confidence, 0.96D),
                        evidence,
                        outline.Level);
                } else {
                    List<PdfUnderstandingSemanticElement> split = SplitElementByLine(
                        candidate.Element,
                        candidate.Line,
                        new PdfUnderstandingSemanticElement(
                            CreateLineRegion(candidate.Element.Region, candidate.Line),
                            PdfUnderstandingSemanticKind.Heading,
                            Math.Max(candidate.Element.Confidence, 0.96D),
                            candidate.Element.Evidence.Concat(new[] { evidence }),
                            outline.Level),
                        workBudget);
                    elements[pageIndex].RemoveAt(candidate.ElementIndex);
                    elements[pageIndex].InsertRange(candidate.ElementIndex, split);
                }
            }
        }
    }

    private static OutlineLineCandidate? FindOutlineLineCandidate(
        List<PdfUnderstandingSemanticElement> elements,
        PdfBookmarkItem outline,
        string outlineText,
        int[] outlineScalars,
        HashSet<(long BaselineY, long XStart, string Text)> usedLines,
        Dictionary<PdfUnderstandingLine, string> normalizedLineText,
        Dictionary<string, int[]> normalizedTextScalars,
        bool requireExactText,
        PdfUnderstandingWorkBudget workBudget) {
        OutlineLineCandidate? candidate = null;
        for (int elementIndex = 0; elementIndex < elements.Count; elementIndex++) {
            PdfUnderstandingSemanticElement element = elements[elementIndex];
            for (int lineIndex = 0; lineIndex < element.Region.Lines.Count; lineIndex++) {
                workBudget.Consume();
                PdfUnderstandingLine line = element.Region.Lines[lineIndex];
                (long BaselineY, long XStart, string Text) key = CreateLineKey(line);
                if (usedLines.Contains(key)) continue;
                if (!normalizedLineText.TryGetValue(line, out string? lineText)) {
                    lineText = PdfTextSimilarity.NormalizeSignaturePreservingDigits(line.Text);
                    normalizedLineText.Add(line, lineText);
                }
                double score;
                if (requireExactText) {
                    if (!string.Equals(lineText, outlineText, StringComparison.Ordinal)) continue;
                    score = 1D;
                } else {
                    if (!normalizedTextScalars.TryGetValue(lineText, out int[]? lineScalars)) {
                        lineScalars = PdfTextSimilarity.GetScalars(lineText);
                        normalizedTextScalars.Add(lineText, lineScalars);
                    }
                    if (!PdfTextSimilarity.TryGetNormalizedSimilarity(
                        lineScalars,
                        outlineScalars,
                        0.9D,
                        out score,
                        workBudget.Consume,
                        workBudget.ThrowIfCancellationRequested)) {
                        continue;
                    }
                }
                var current = new OutlineLineCandidate(
                    element,
                    elementIndex,
                    line,
                    key,
                    score,
                    outline.DestinationTop.HasValue
                        ? Math.Abs(line.BaselineY - outline.DestinationTop.Value)
                        : 0D);
                if (candidate is null || IsBetterOutlineCandidate(current, candidate)) candidate = current;
            }
        }
        return candidate;
    }

    private static (long BaselineY, long XStart, string Text) CreateLineKey(PdfUnderstandingLine line) =>
        (BitConverter.DoubleToInt64Bits(line.BaselineY), BitConverter.DoubleToInt64Bits(line.XStart), line.Text);

    private static TaggedContentRoleIndex? BuildTaggedContentRoleIndex(
        PdfReadDocument document,
        TaggedStructureGraph? graph,
        PdfUnderstandingWorkBudget workBudget) {
        if (graph is null) return null;
        PdfTaggedContentInfo tagged = graph.Tagged;

        var index = new TaggedContentRoleIndex();
        // The binding's roles live in this list until the next element; the index copies them.
        var roles = new List<string>();
        var visited = new HashSet<int>();
        foreach (PdfStructureElementInfo structureElement in tagged.StructureElements) {
            if (!graph.ReachableObjectNumbers.Contains(structureElement.ObjectNumber)) continue;
            IReadOnlyList<PdfMarkedContentReference> references = structureElement.MarkedContentReferences;
            if (references.Count == 0) continue;
            TaggedStructureBinding? binding = ResolveTaggedBinding(
                graph,
                structureElement,
                roles,
                visited,
                workBudget);
            if (!binding.HasValue) continue;
            for (int referenceIndex = 0; referenceIndex < references.Count; referenceIndex++) {
                PdfMarkedContentReference reference = references[referenceIndex];
                workBudget.Consume();
                int? pageObjectNumber = reference.PageObjectNumber ?? binding.Value.PageObjectNumber;
                int? pageNumber = pageObjectNumber.HasValue
                    ? document.GetPageNumberForObject(pageObjectNumber.Value, workBudget.CancellationToken)
                    : null;
                if (!pageNumber.HasValue) continue;
                index.Add(
                    pageNumber.Value,
                    new MarkedContentKey(reference.ContentStreamObjectNumber, reference.MarkedContentId),
                    binding.Value.Roles,
                    binding.Value.AlternativeText,
                    binding.Value.ListContent,
                    binding.Value.ContentsContent);
                index.AddParagraphOwner(
                    pageNumber.Value,
                    new MarkedContentKey(reference.ContentStreamObjectNumber, reference.MarkedContentId),
                    binding.Value.ParagraphOwner);
            }
        }
        return index.IsEmpty ? null : index;
    }

    private static void ApplyTaggedImageEvidence(
        PdfReadDocument document,
        int[] pageNumbers,
        IReadOnlyList<PdfUnderstandingImageRegion>[] imageRegions,
        TaggedContentRoleIndex? taggedRoles,
        PdfUnderstandingWorkBudget workBudget) {
        if (taggedRoles is null) return;
        for (int pageIndex = 0; pageIndex < imageRegions.Length; pageIndex++) {
            int pageNumber = pageNumbers[pageIndex];
            PdfReadPage readPage = document.Pages[pageNumber - 1];
            PdfUnderstandingImageRegion[] current = imageRegions[pageIndex].ToArray();
            for (int imageIndex = 0; imageIndex < current.Length; imageIndex++) {
                workBudget.Consume();
                PdfUnderstandingImageRegion region = current[imageIndex];
                PdfImagePlacement placement = region.Placement;
                if (!placement.MarkedContentId.HasValue) continue;
                var key = new MarkedContentKey(placement.ContentStreamObjectNumber, placement.MarkedContentId.Value);
                IReadOnlyList<string> roles = taggedRoles.GetRoles(pageNumber, readPage, key);
                if (!roles.Any(static role => string.Equals(role, "Figure", StringComparison.OrdinalIgnoreCase))) continue;
                string? alternativeText = taggedRoles.GetAlternativeText(pageNumber, readPage, key);
                current[imageIndex] = new PdfUnderstandingImageRegion(
                    placement,
                    region.Caption,
                    Math.Max(region.Confidence, 0.96D),
                    region.Evidence.Concat(new[] {
                        new PdfInferenceEvidence(
                            "image-region-tagged-figure",
                            "A tagged-PDF Figure structure element owns the image marked content.",
                            0.98D)
                    }),
                    isFigure: true,
                    altText: alternativeText ?? region.AltText);
            }
            imageRegions[pageIndex] = Array.AsReadOnly(current);
        }
    }

    private static void ApplyTaggedStructureEvidence(
        PdfReadDocument document,
        int[] pageNumbers,
        IReadOnlyList<PdfUnderstandingPageResult> pages,
        List<PdfUnderstandingSemanticElement>[] elements,
        TaggedContentRoleIndex? taggedRoles,
        TaggedNoteIndex? taggedNotes,
        PdfUnderstandingWorkBudget workBudget) {
        if (taggedRoles is null) return;
        var markedContentKeys = new List<MarkedContentKey>();
        var markedContentKeySet = new HashSet<MarkedContentKey>();
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            int pageNumber = pageNumbers[pageIndex];
            PdfReadPage readPage = document.Pages[pageNumber - 1];
            if (!taggedRoles.HasPage(pageNumber)) continue;
            var enriched = new List<PdfUnderstandingSemanticElement>(elements[pageIndex].Count);
            var ownerByLine = new Dictionary<PdfUnderstandingLine, int>();
            double? bodyFontSize = BodyFontSizeBesideNotes(pages[pageIndex], readPage, taggedNotes, workBudget);
            for (int elementIndex = 0; elementIndex < elements[pageIndex].Count; elementIndex++) {
                workBudget.Consume();
                PdfUnderstandingSemanticElement current = WithoutNoteSizedHeading(elements[pageIndex][elementIndex], bodyFontSize);
                var matches = new List<TaggedLineMatch>();
                for (int lineIndex = 0; lineIndex < current.Region.Lines.Count; lineIndex++) {
                    PdfUnderstandingLine line = current.Region.Lines[lineIndex];
                    CollectDistinctMarkedContent(line, markedContentKeys, markedContentKeySet);
                    int keyCount = markedContentKeys.Count;
                    if (keyCount == 0) continue;
                    workBudget.Consume(keyCount);
                    TaggedRole? bestRole = null;
                    for (int keyIndex = 0; keyIndex < keyCount; keyIndex++) {
                        IReadOnlyList<string> keyRoles = taggedRoles.GetRoles(pageNumber, readPage, markedContentKeys[keyIndex]);
                        for (int roleIndex = 0; roleIndex < keyRoles.Count; roleIndex++) {
                            TaggedRole? role = TryMapTaggedRole(keyRoles[roleIndex]);
                            // The first role with the lowest priority, then the lowest level, wins.
                            if (role.HasValue && (!bestRole.HasValue || IsPreferredTaggedRole(role.Value, bestRole.Value))) bestRole = role;
                        }
                    }
                    if (!bestRole.HasValue) continue;
                    int? listOwner = null;
                    for (int keyIndex = 0; keyIndex < keyCount; keyIndex++) {
                        TaggedListContent? membership = taggedRoles.GetListContent(pageNumber, readPage, markedContentKeys[keyIndex]);
                        if (!membership.HasValue || (listOwner.HasValue && listOwner.Value != membership.Value.ObjectNumber)) {
                            listOwner = null;
                            break;
                        }
                        listOwner = membership.Value.ObjectNumber;
                    }
                    int? paragraphOwner = bestRole.Value.Kind is PdfUnderstandingSemanticKind.Paragraph or PdfUnderstandingSemanticKind.Heading
                        ? taggedRoles.GetParagraphOwner(pageNumber, readPage, markedContentKeys)
                        : null;
                    matches.Add(new TaggedLineMatch(line, markedContentKeys.ToArray(), bestRole.Value, listOwner, paragraphOwner));
                    if (paragraphOwner.HasValue && !listOwner.HasValue) ownerByLine[line] = paragraphOwner.Value;
                }
                if (matches.Count == 0) {
                    enriched.Add(current);
                    continue;
                }

                bool coversWholeRegion = matches.Count == current.Region.Lines.Count &&
                    matches.All(match => match.Role.Kind == matches[0].Role.Kind && match.Role.Level == matches[0].Role.Level &&
                        match.ListOwner == matches[0].ListOwner);
                if (coversWholeRegion) {
                    if (!TrySplitTaggedParagraphs(current, matches, enriched, workBudget)) {
                        enriched.Add(WithTaggedEvidence(current, matches[0]));
                    }
                    continue;
                }
                var matchByLine = matches.ToDictionary(static match => match.Line);
                for (int lineIndex = 0; lineIndex < current.Region.Lines.Count; lineIndex++) {
                    workBudget.Consume();
                    PdfUnderstandingLine line = current.Region.Lines[lineIndex];
                    PdfUnderstandingSemanticElement lineElement = CreateSplitLineElement(current, line);
                    if (matchByLine.TryGetValue(line, out TaggedLineMatch match)) {
                        int last = LastLineOfTaggedParagraph(current.Region.Lines, lineIndex, match, matchByLine);
                        if (last > lineIndex) {
                            workBudget.Consume(last - lineIndex);
                            lineElement = CreateTaggedParagraph(current, lineIndex, last);
                            lineIndex = last;
                        }
                        enriched.Add(WithTaggedEvidence(lineElement, match));
                    } else if (lineElement.Kind == PdfUnderstandingSemanticKind.ListItem &&
                        matches.Any(static item => item.ListOwner.HasValue) && !ContentStructureExtractor.IsListItemText(line.Text)) {
                        enriched.Add(new PdfUnderstandingSemanticElement(lineElement.Region, PdfUnderstandingSemanticKind.Paragraph,
                            lineElement.Confidence, lineElement.Evidence));
                    } else {
                        enriched.Add(lineElement);
                    }
                }
            }
            elements[pageIndex] = JoinTaggedParagraphs(enriched, ownerByLine, workBudget);
        }
    }

    // Lines usually carry a few marked-content keys, so a short list is searched directly; the set takes over beyond that.
    private const int MarkedContentKeysWithoutSet = 16;

    /// <summary>Collects the line's distinct marked-content keys in first-seen order.</summary>
    private static void CollectDistinctMarkedContent(
        PdfUnderstandingLine line,
        List<MarkedContentKey> keys,
        HashSet<MarkedContentKey> keySet) {
        keys.Clear();
        bool usingSet = false;
        IReadOnlyList<PdfUnderstandingWord> words = line.Words;
        for (int wordIndex = 0; wordIndex < words.Count; wordIndex++) {
            IReadOnlyList<PdfTextSpan> runs = words[wordIndex].SourceRuns;
            for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                PdfTextSpan run = runs[runIndex];
                if (!run.MarkedContentId.HasValue) continue;
                var key = new MarkedContentKey(run.ContentStreamObjectNumber, run.MarkedContentId.Value);
                if (usingSet) {
                    if (keySet.Add(key)) keys.Add(key);
                    continue;
                }
                if (keys.Contains(key)) continue;
                keys.Add(key);
                if (keys.Count > MarkedContentKeysWithoutSet) {
                    keySet.Clear();
                    keySet.UnionWith(keys);
                    usingSet = true;
                }
            }
        }
    }

    private static bool IsPreferredTaggedRole(TaggedRole candidate, TaggedRole best) {
        if (candidate.Priority != best.Priority) return candidate.Priority < best.Priority;
        return (candidate.Level ?? int.MaxValue) < (best.Level ?? int.MaxValue);
    }

    private static void ApplyTaggedTableHeaderEvidence(
        PdfReadDocument document,
        int[] pageNumbers,
        IReadOnlyList<PdfUnderstandingTableCandidate>[] tableCandidates,
        TaggedContentRoleIndex? taggedRoles,
        PdfUnderstandingWorkBudget workBudget) {
        if (taggedRoles is null) return;
        for (int pageIndex = 0; pageIndex < tableCandidates.Length; pageIndex++) {
            int pageNumber = pageNumbers[pageIndex];
            PdfReadPage readPage = document.Pages[pageNumber - 1];
            IReadOnlyList<PdfUnderstandingTableCandidate> source = tableCandidates[pageIndex];
            PdfUnderstandingTableCandidate[]? updated = null;
            for (int tableIndex = 0; tableIndex < source.Count; tableIndex++) {
                workBudget.Consume();
                PdfUnderstandingTableCandidate candidate = source[tableIndex];
                if (candidate.SourceKind != PdfLogicalContentSourceKind.Native ||
                    candidate.Rows.Count < 2 ||
                    candidate.TaggedSegment is { HeaderRowCount: > 0 } ||
                    !HasTaggedHeaderRow(candidate, pageNumber, readPage, taggedRoles, workBudget)) continue;
                updated ??= source.ToArray();
                updated[tableIndex] = candidate.WithAdditionalEvidence(
                    new PdfInferenceEvidence(
                        "table-tagged-header-row",
                        "Tagged-PDF THead or top-row TH structure identifies the first table row as column headers.",
                        0.99D),
                    0.98D);
            }
            if (updated is not null) tableCandidates[pageIndex] = Array.AsReadOnly(updated);
        }
    }

    private static bool HasTaggedHeaderRow(
        PdfUnderstandingTableCandidate candidate,
        int pageNumber,
        PdfReadPage readPage,
        TaggedContentRoleIndex taggedRoles,
        PdfUnderstandingWorkBudget workBudget) {
        var topRowKeys = new HashSet<MarkedContentKey>();
        double topBaseline = candidate.SourceLines.Count == 0
            ? double.NaN
            : candidate.SourceLines.Max(static line => line.BaselineY);
        double topTolerance = candidate.SourceLines.Count == 0
            ? 0D
            : Math.Max(1D, candidate.SourceLines.Max(static line => line.FontSize) * 0.35D);
        for (int lineIndex = 0; lineIndex < candidate.SourceLines.Count; lineIndex++) {
            PdfUnderstandingLine line = candidate.SourceLines[lineIndex];
            bool belongsToTopRow = Math.Abs(line.BaselineY - topBaseline) <= topTolerance;
            for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                IReadOnlyList<PdfTextSpan> runs = line.Words[wordIndex].SourceRuns;
                for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                    workBudget.Consume();
                    PdfTextSpan run = runs[runIndex];
                    if (!run.MarkedContentId.HasValue) continue;
                    var key = new MarkedContentKey(run.ContentStreamObjectNumber, run.MarkedContentId.Value);
                    IReadOnlyList<string> roles = taggedRoles.GetRoles(pageNumber, readPage, key);
                    if (roles.Any(static role => string.Equals(role, "THead", StringComparison.OrdinalIgnoreCase))) return true;
                    if (belongsToTopRow &&
                        roles.Any(static role => string.Equals(role, "TH", StringComparison.OrdinalIgnoreCase))) {
                        topRowKeys.Add(key);
                    }
                }
            }
        }
        return topRowKeys.Count >= candidate.Columns.Count;
    }

    private static List<PdfUnderstandingSemanticElement> SplitElementByLine(
        PdfUnderstandingSemanticElement source,
        PdfUnderstandingLine replacementLine,
        PdfUnderstandingSemanticElement replacement,
        PdfUnderstandingWorkBudget workBudget) {
        var split = new List<PdfUnderstandingSemanticElement>(source.Region.Lines.Count);
        for (int lineIndex = 0; lineIndex < source.Region.Lines.Count; lineIndex++) {
            workBudget.Consume();
            PdfUnderstandingLine line = source.Region.Lines[lineIndex];
            split.Add(ReferenceEquals(line, replacementLine)
                ? replacement
                : CreateSplitLineElement(source, line));
        }
        return split;
    }

    private static PdfUnderstandingSemanticElement CreateSplitLineElement(
        PdfUnderstandingSemanticElement source,
        PdfUnderstandingLine line) {
        if (!ContentStructureExtractor.IsListItemText(line.Text)) {
            return new PdfUnderstandingSemanticElement(
                CreateLineRegion(source.Region, line),
                source.Kind,
                source.Confidence,
                source.Evidence,
                source.Level);
        }

        IEnumerable<PdfInferenceEvidence> evidence = source.Evidence;
        if (!source.Evidence.Any(static item =>
                string.Equals(item.Code, "semantic-list-marker", StringComparison.Ordinal))) {
            evidence = evidence.Concat(new[] {
                new PdfInferenceEvidence(
                    "semantic-list-marker",
                    "The split line begins with a bullet or numbered marker.",
                    0.4D)
            });
        }
        return new PdfUnderstandingSemanticElement(
            CreateLineRegion(source.Region, line),
            PdfUnderstandingSemanticKind.ListItem,
            Math.Max(source.Confidence, 0.9D),
            evidence);
    }

    private static PdfUnderstandingRegion CreateLineRegion(
        PdfUnderstandingRegion source,
        PdfUnderstandingLine line) =>
        new(new[] { line }, line.Confidence, source.Evidence);

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfReadingOrderEvidence> BuildReadingOrderEvidence(
        IReadOnlyList<PdfReadingOrderEvidence> source,
        PdfUnderstandingRegion[] regions,
        PdfUnderstandingWorkBudget workBudget) {
        var evidenceByLine = new Dictionary<PdfUnderstandingLine, PdfReadingOrderEvidence>();
        for (int evidenceIndex = 0; evidenceIndex < source.Count; evidenceIndex++) {
            PdfReadingOrderEvidence evidence = source[evidenceIndex];
            for (int lineIndex = 0; lineIndex < evidence.Region.Lines.Count; lineIndex++) {
                workBudget.Consume();
                evidenceByLine[evidence.Region.Lines[lineIndex]] = evidence;
            }
        }
        var result = new PdfReadingOrderEvidence[regions.Length];
        for (int regionIndex = 0; regionIndex < regions.Length; regionIndex++) {
            workBudget.Consume();
            PdfUnderstandingRegion region = regions[regionIndex];
            PdfReadingOrderEvidence? sourceEvidence = region.Lines.Count > 0 &&
                evidenceByLine.TryGetValue(region.Lines[0], out PdfReadingOrderEvidence? matched)
                    ? matched
                    : null;
            result[regionIndex] = new PdfReadingOrderEvidence(
                regionIndex,
                region,
                sourceEvidence?.Confidence ?? region.Confidence,
                sourceEvidence?.Evidence ?? Array.Empty<PdfInferenceEvidence>());
        }
        return Array.AsReadOnly(result);
    }

    /// <summary>The font size of at least half of the text outside tables, or zero when no size has that much or the document is short.</summary>
    private static double GetDocumentBodyFontSize(List<PdfUnderstandingSemanticElement>[] elements, PdfUnderstandingWorkBudget workBudget) {
        if (elements.Length < 3) return 0D;
        var charactersBySize = new Dictionary<double, long>();
        long total = 0;
        foreach (PdfUnderstandingSemanticElement element in elements.SelectMany(static page => page)) {
            workBudget.Consume(1 + element.Region.Lines.Count);
            if (element.Kind == PdfUnderstandingSemanticKind.Table) continue;
            foreach (PdfUnderstandingLine line in element.Region.Lines) {
                double size = Math.Round(line.FontSize * 2D) / 2D;
                charactersBySize[size] = (charactersBySize.TryGetValue(size, out long known) ? known : 0) + line.Text.Length;
                total += line.Text.Length;
            }
        }
        if (total == 0) return 0D;
        KeyValuePair<double, long> most = charactersBySize.OrderByDescending(static item => item.Value).ThenBy(static item => item.Key).First();
        return most.Value * 2 >= total ? most.Key : 0D;
    }

    private static void ApplyHeadingFontTierEvidence(List<PdfUnderstandingSemanticElement>[] elements, PdfUnderstandingWorkBudget workBudget) {
        double bodyFontSize = GetDocumentBodyFontSize(elements, workBudget);
        var candidates = new List<(int PageIndex, int ElementIndex, double FontSize)>();
        var fontSizes = new List<double>();
        for (int pageIndex = 0; pageIndex < elements.Length; pageIndex++) {
            for (int elementIndex = 0; elementIndex < elements[pageIndex].Count; elementIndex++) {
                workBudget.Consume();
                PdfUnderstandingSemanticElement element = elements[pageIndex][elementIndex];
                if (element.Kind != PdfUnderstandingSemanticKind.Heading ||
                    element.Level.HasValue ||
                    element.Region.Lines.Count == 0) continue;
                double fontSize = element.Region.Lines.Max(static line => line.FontSize);
                // On a page of notes, sources or figures the body text of the document is large.
                if (fontSize <= bodyFontSize * 1.05D && element.Evidence.Any(static evidence => evidence.Code is "semantic.large-font" or "semantic.local-font-transition") &&
                    !element.Region.Lines.All(static line => line.Words.All(static word => word.SourceRuns.All(static run => run.Bold)))) {
                    elements[pageIndex][elementIndex] = WithEvidence(element, PdfUnderstandingSemanticKind.Paragraph, 0.72D,
                        new PdfInferenceEvidence("semantic-document-body-font", "The text has the font size of the document's body text.", 0.8D));
                    continue;
                }
                candidates.Add((
                    pageIndex,
                    elementIndex,
                    fontSize));
                fontSizes.Add(fontSize);
            }
        }
        if (candidates.Count == 0) return;

        Dictionary<double, int> tierByFontSize = PdfHeadingFontTierAnalysis.BuildLookup(fontSizes, () => workBudget.Consume());

        foreach ((int pageIndex, int elementIndex, double fontSize) in candidates) {
            workBudget.Consume();
            int level = Math.Min(6, tierByFontSize[fontSize]);
            PdfUnderstandingSemanticElement current = elements[pageIndex][elementIndex];
            elements[pageIndex][elementIndex] = WithEvidence(
                current,
                current.Kind,
                current.Confidence,
                new PdfInferenceEvidence(
                    "semantic-document-heading-font-tier",
                    "The heading level was ranked from document-wide heading font tiers.",
                    0.8D),
                level);
        }
    }

    private static string ResolveRole(PdfTaggedContentInfo tagged, string role) {
        if (!tagged.RoleMap.TryGetValue(role, out string? mapped)) return role;
        // The generated deep-heading roles use H6 for standard-role compatibility,
        // while their explicit names retain the authored hierarchy for readers.
        if ((role == "H7" || role == "H8" || role == "H9") && mapped == "H6") return role;
        return mapped;
    }

    private static TaggedStructureBinding? ResolveTaggedBinding(
        TaggedStructureGraph graph,
        PdfStructureElementInfo structureElement,
        List<string> roles,
        HashSet<int> visited,
        PdfUnderstandingWorkBudget workBudget) {
        visited.Clear();
        roles.Clear();
        PdfStructureElementInfo? current = structureElement;
        int? pageObjectNumber = null;
        string? alternativeText = null;
        int? listOwner = null;
        int listItemDepth = 0;
        int listContainerDepth = 0;
        bool listLabel = false;
        int? contentsOwner = null;
        int contentsDepth = 0;
        int? paragraphOwner = null;
        bool groupsParagraphs = false;
        bool isNote = false;
        while (current is not null && visited.Add(current.ObjectNumber)) {
            workBudget.Consume();
            pageObjectNumber ??= current.PageObjectNumber;
            if (!string.IsNullOrWhiteSpace(current.StructureType)) {
                string candidate = ResolveRole(graph.Tagged, current.StructureType!);
                // A note is tagged where its mark stands. Its text is no part of the list item around the mark.
                if (isNote && candidate.ToUpperInvariant() is "L" or "LI" or "LBODY" or "LBL") candidate = "Span";
                isNote |= !listOwner.HasValue && IsNote(graph, current) && TryFindNoteReference(graph, current, workBudget, out _);
                // Some producers put the whole document in a heading. One around divisions with paragraphs is not the heading of their text.
                if (groupsParagraphs && TryMapTaggedRole(candidate) is { Kind: PdfUnderstandingSemanticKind.Heading }) candidate = "Div";
                groupsParagraphs |= candidate.ToUpperInvariant() is "DIV" or "SECT" or "PART" or "ART" && ContainsIgnoreCase(roles, "P");
                if (TryMapTaggedRole(candidate) is { Kind: PdfUnderstandingSemanticKind.Paragraph or PdfUnderstandingSemanticKind.Heading }) paragraphOwner ??= current.ObjectNumber;
                if (!listOwner.HasValue && string.Equals(candidate, "Lbl", StringComparison.OrdinalIgnoreCase)) listLabel = true;
                // Some producers nest an L directly under another L, without an intervening LI.
                if (string.Equals(candidate, "L", StringComparison.OrdinalIgnoreCase)) listContainerDepth++;
                if (string.Equals(candidate, "LI", StringComparison.OrdinalIgnoreCase)) {
                    listOwner ??= current.ObjectNumber;
                    listItemDepth++;
                }
                if (string.Equals(candidate, "TOCI", StringComparison.OrdinalIgnoreCase)) contentsOwner ??= current.ObjectNumber;
                if (string.Equals(candidate, "TOC", StringComparison.OrdinalIgnoreCase)) contentsDepth++;
                if (!ContainsIgnoreCase(roles, candidate)) roles.Add(candidate);
                if (alternativeText is null &&
                    string.Equals(candidate, "Figure", StringComparison.OrdinalIgnoreCase) &&
                    !string.IsNullOrWhiteSpace(current.AlternateText)) {
                    alternativeText = current.AlternateText;
                }
            }
            current = current.ParentObjectNumber.HasValue &&
                graph.StructuresByObject.TryGetValue(current.ParentObjectNumber.Value, out PdfStructureElementInfo? parent)
                ? parent
                : null;
        }
        return roles.Count == 0
            ? null
            : new TaggedStructureBinding(roles, pageObjectNumber, alternativeText,
                listOwner.HasValue ? new TaggedListContent(listOwner.Value, Math.Max(listItemDepth, listContainerDepth), listLabel) : null,
                contentsOwner.HasValue ? new TaggedContentsContent(contentsOwner.Value, Math.Max(1, contentsDepth)) : null,
                paragraphOwner);
    }

    private static bool ContainsIgnoreCase(List<string> values, string value) {
        for (int index = 0; index < values.Count; index++) {
            if (string.Equals(values[index], value, StringComparison.OrdinalIgnoreCase)) return true;
        }
        return false;
    }

    private static TaggedRole? TryMapTaggedRole(string role) {
        int? headingLevel = HeadingLevel(role);
        if (headingLevel.HasValue) return new TaggedRole(role, PdfUnderstandingSemanticKind.Heading, headingLevel, 0);
        if (string.Equals(role, "H", StringComparison.OrdinalIgnoreCase)) return new TaggedRole(role, PdfUnderstandingSemanticKind.Heading, null, 0);
        if (string.Equals(role, "P", StringComparison.OrdinalIgnoreCase)) return new TaggedRole(role, PdfUnderstandingSemanticKind.Paragraph, null, 1);
        if (string.Equals(role, "LI", StringComparison.OrdinalIgnoreCase)) return new TaggedRole(role, PdfUnderstandingSemanticKind.ListItem, null, 2);
        if (string.Equals(role, "Table", StringComparison.OrdinalIgnoreCase)) return new TaggedRole(role, PdfUnderstandingSemanticKind.Table, null, 3);
        if (string.Equals(role, "Caption", StringComparison.OrdinalIgnoreCase)) return new TaggedRole(role, PdfUnderstandingSemanticKind.Caption, null, 0);
        if (string.Equals(role, "Header", StringComparison.OrdinalIgnoreCase)) return new TaggedRole(role, PdfUnderstandingSemanticKind.Header, null, 5);
        if (string.Equals(role, "Footer", StringComparison.OrdinalIgnoreCase)) return new TaggedRole(role, PdfUnderstandingSemanticKind.Footer, null, 5);
        return null;
    }

    private static PdfUnderstandingSemanticElement WithTaggedEvidence(
        PdfUnderstandingSemanticElement current,
        TaggedLineMatch match) {
        // Producers often tag a document title as a plain paragraph (or a role map sends a custom "Title" role to
        // P). A short region set materially larger than the body keeps its heading semantics.
        if (match.Role.Kind == PdfUnderstandingSemanticKind.Paragraph &&
            current.Kind == PdfUnderstandingSemanticKind.Heading &&
            current.Region.Lines.Count <= 2 &&
            current.Evidence.Any(static evidence => evidence.Code is "semantic.large-font" or "semantic.local-font-transition")) {
            return WithEvidence(
                current,
                PdfUnderstandingSemanticKind.Heading,
                current.Confidence,
                new PdfInferenceEvidence(
                    "semantic-tagged-paragraph-display-heading",
                    "Tagged-PDF role " + match.Role.Name + " covers a short line set materially larger than the body text.",
                    0.7D));
        }
        // Producers without a caption style tag a caption as a paragraph too. Its label still says what it is.
        if (match.Role.Kind == PdfUnderstandingSemanticKind.Paragraph &&
            current.Kind == PdfUnderstandingSemanticKind.Caption &&
            IsLabelledCaption(current.Region.Text)) return current;
        return WithTaggedEvidenceCore(current, match);
    }

    /// <summary>Whether the text starts with a word and a number, in either order: "Figure 2.", "Рис. 2" or "2-rasm".</summary>
    private static bool IsLabelledCaption(string text) {
        string trimmed = text.TrimStart();
        int index = 0;
        bool letter = false, digit = false;
        for (int word = 0; word < 2 && index < trimmed.Length; word++) {
            for (; index < trimmed.Length && !char.IsWhiteSpace(trimmed[index]); index++) {
                letter |= char.IsLetter(trimmed[index]);
                digit |= CharUnicodeInfo.GetDecimalDigitValue(trimmed, index) >= 0;
            }
            if (letter && digit) return true;
            while (index < trimmed.Length && char.IsWhiteSpace(trimmed[index])) index++;
        }
        return false;
    }

    private static PdfUnderstandingSemanticElement WithTaggedEvidenceCore(
        PdfUnderstandingSemanticElement current,
        TaggedLineMatch match) => WithEvidence(
            current,
            match.Role.Kind,
            Math.Max(current.Confidence, 0.96D),
            new PdfInferenceEvidence(
                "semantic-tagged-pdf-role",
                "Tagged-PDF role " + match.Role.Name + " owns marked content " +
                    string.Join(", ", match.MarkedContent.Select(static item => item.Format())) + ".",
                0.98D),
            match.Role.Level ?? current.Level,
            match.ParagraphOwner);

    private static PdfUnderstandingSemanticElement WithEvidence(
        PdfUnderstandingSemanticElement current,
        PdfUnderstandingSemanticKind kind,
        double confidence,
        PdfInferenceEvidence evidence,
        int? level = null,
        int? taggedParagraph = null) => new PdfUnderstandingSemanticElement(
            current.Region,
            kind,
            confidence,
            current.Evidence.Concat(new[] { evidence }),
            level ?? current.Level) { TaggedParagraph = taggedParagraph ?? current.TaggedParagraph };

    internal static int? HeadingLevel(string role) =>
        role.Length == 2 && (role[0] == 'H' || role[0] == 'h') && char.IsDigit(role[1])
            && role[1] >= '1' && role[1] <= '9'
            ? role[1] - '0'
            : null;

    private static IEnumerable<PdfBookmarkItem> FlattenOutlines(IReadOnlyList<PdfBookmarkItem> outlines) {
        var stack = new Stack<(IReadOnlyList<PdfBookmarkItem> Items, int Index)>();
        stack.Push((outlines, 0));
        while (stack.Count > 0) {
            (IReadOnlyList<PdfBookmarkItem> items, int index) = stack.Pop();
            if (index >= items.Count) continue;
            PdfBookmarkItem current = items[index];
            stack.Push((items, index + 1));
            yield return current;
            if (current.Children.Count > 0) stack.Push((current.Children, 0));
        }
    }

    internal static IReadOnlyDictionary<int, IReadOnlyList<PdfBookmarkItem>> IndexOutlinesByPage(
        IReadOnlyList<PdfBookmarkItem> outlines,
        PdfUnderstandingWorkBudget workBudget) {
        var mutable = new Dictionary<int, List<PdfBookmarkItem>>();
        foreach (PdfBookmarkItem outline in FlattenOutlines(outlines)) {
            workBudget.Consume();
            if (!outline.PageNumber.HasValue) continue;
            if (!mutable.TryGetValue(outline.PageNumber.Value, out List<PdfBookmarkItem>? pageOutlines)) {
                pageOutlines = new List<PdfBookmarkItem>();
                mutable.Add(outline.PageNumber.Value, pageOutlines);
            }
            pageOutlines.Add(outline);
        }

        return mutable.ToDictionary(
            static pair => pair.Key,
            static pair => (IReadOnlyList<PdfBookmarkItem>)pair.Value.AsReadOnly());
    }

    private static bool IsBetterOutlineCandidate(OutlineLineCandidate current, OutlineLineCandidate previous) {
        int distance = current.DestinationDistance.CompareTo(previous.DestinationDistance);
        if (distance != 0) return distance < 0;
        int fontSize = current.Line.FontSize.CompareTo(previous.Line.FontSize);
        if (fontSize != 0) return fontSize > 0;
        int score = current.Score.CompareTo(previous.Score);
        if (score != 0) return score > 0;
        return current.Element.Region.Lines.Count < previous.Element.Region.Lines.Count;
    }

    private enum PageEdge { None, Header, Footer }

    private readonly struct PageEdgeCandidate {
        internal PageEdgeCandidate(int pageIndex, int elementIndex, int pageNumber, PageEdge edge, string signature, string exactSignature,
            bool canRun, bool isHeading, bool isTable, double top, double bottom, double normalizedLeft, double normalizedWidth) {
            PageIndex = pageIndex;
            ElementIndex = elementIndex;
            PageNumber = pageNumber;
            Edge = edge;
            Signature = signature;
            ExactSignature = exactSignature;
            CanRun = canRun;
            IsHeading = isHeading;
            IsTable = isTable;
            Top = top;
            Bottom = bottom;
            NormalizedLeft = normalizedLeft;
            NormalizedWidth = normalizedWidth;
        }
        internal int PageIndex { get; }
        internal int ElementIndex { get; }
        internal int PageNumber { get; }
        internal PageEdge Edge { get; }
        /// <summary>The text with every number replaced by the same sign.</summary>
        internal string Signature { get; }
        internal string ExactSignature { get; }
        /// <summary>Whether text of this kind can be a header or footer. Other text only shows where the body starts.</summary>
        internal bool CanRun { get; }
        internal bool IsHeading { get; }
        internal bool IsTable { get; }
        internal double Top { get; }
        internal double Bottom { get; }
        internal double NormalizedLeft { get; }
        internal double NormalizedWidth { get; }
    }

    private readonly record struct PageEdgeSignature(PageEdge Edge, string Signature);

    private readonly record struct PageEdgeGeometryKey(long NormalizedLeft, long NormalizedWidth);

    private sealed class PageEdgeGeometryGroup {
        internal PageEdgeGeometryGroup(double normalizedLeft, double normalizedWidth) {
            NormalizedLeft = normalizedLeft;
            NormalizedWidth = normalizedWidth;
        }
        internal double NormalizedLeft { get; }
        internal double NormalizedWidth { get; }
        internal List<int> CandidateIndexes { get; } = new List<int>();
        internal HashSet<int> PageNumbers { get; } = new HashSet<int>();
    }

    private readonly record struct TaggedRole(
        string Name,
        PdfUnderstandingSemanticKind Kind,
        int? Level,
        int Priority);

    private readonly record struct TaggedStructureBinding(
        IReadOnlyList<string> Roles,
        int? PageObjectNumber,
        string? AlternativeText,
        TaggedListContent? ListContent,
        TaggedContentsContent? ContentsContent,
        int? ParagraphOwner);

    private sealed class OutlineLineCandidate {
        internal OutlineLineCandidate(
            PdfUnderstandingSemanticElement element,
            int elementIndex,
            PdfUnderstandingLine line,
            (long BaselineY, long XStart, string Text) key,
            double score,
            double destinationDistance) {
            Element = element;
            ElementIndex = elementIndex;
            Line = line;
            Key = key;
            Score = score;
            DestinationDistance = destinationDistance;
        }
        internal PdfUnderstandingSemanticElement Element { get; }
        internal int ElementIndex { get; }
        internal PdfUnderstandingLine Line { get; }
        internal (long BaselineY, long XStart, string Text) Key { get; }
        internal double Score { get; }
        internal double DestinationDistance { get; }
    }

    private readonly record struct MarkedContentKey(int? ContentStreamObjectNumber, int MarkedContentId) {
        internal string Format() => ContentStreamObjectNumber.HasValue
            ? MarkedContentId.ToString(System.Globalization.CultureInfo.InvariantCulture) + " in stream " +
                ContentStreamObjectNumber.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)
            : MarkedContentId.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    private sealed partial class TaggedContentRoleIndex {
        private readonly Dictionary<int, Dictionary<MarkedContentKey, List<string>>> _rolesByPage = new();
        private readonly Dictionary<int, Dictionary<MarkedContentKey, string>> _alternativeTextByPage = new();
        private readonly Dictionary<int, Dictionary<int, List<MarkedContentKey>>> _scopedKeysByPageAndMcid = new();

        internal bool IsEmpty => _rolesByPage.Count == 0;

        internal void Add(
            int pageNumber,
            MarkedContentKey key,
            IReadOnlyList<string> roles,
            string? alternativeText,
            TaggedListContent? listContent,
            TaggedContentsContent? contentsContent) {
            AddListContent(pageNumber, key, listContent);
            AddContentsContent(pageNumber, key, contentsContent);
            if (!_rolesByPage.TryGetValue(pageNumber, out Dictionary<MarkedContentKey, List<string>>? pageRoles)) {
                pageRoles = new Dictionary<MarkedContentKey, List<string>>();
                _rolesByPage.Add(pageNumber, pageRoles);
            }
            if (!pageRoles.TryGetValue(key, out List<string>? values)) {
                values = new List<string>(roles.Count);
                pageRoles.Add(key, values);
            }
            for (int index = 0; index < roles.Count; index++) {
                string role = roles[index];
                if (!ContainsIgnoreCase(values, role)) values.Add(role);
            }
            if (key.ContentStreamObjectNumber.HasValue) {
                if (!_scopedKeysByPageAndMcid.TryGetValue(pageNumber, out Dictionary<int, List<MarkedContentKey>>? pageScopedKeys)) {
                    pageScopedKeys = new Dictionary<int, List<MarkedContentKey>>();
                    _scopedKeysByPageAndMcid.Add(pageNumber, pageScopedKeys);
                }
                if (!pageScopedKeys.TryGetValue(key.MarkedContentId, out List<MarkedContentKey>? scopedKeys)) {
                    scopedKeys = new List<MarkedContentKey>();
                    pageScopedKeys.Add(key.MarkedContentId, scopedKeys);
                }
                if (!scopedKeys.Contains(key)) scopedKeys.Add(key);
            }
            if (!string.IsNullOrWhiteSpace(alternativeText)) {
                if (!_alternativeTextByPage.TryGetValue(pageNumber, out Dictionary<MarkedContentKey, string>? pageAlternativeText)) {
                    pageAlternativeText = new Dictionary<MarkedContentKey, string>();
                    _alternativeTextByPage.Add(pageNumber, pageAlternativeText);
                }
#pragma warning disable CA1864 // Dictionary.TryAdd is unavailable for the net472 and netstandard2.0 targets.
                if (!pageAlternativeText.ContainsKey(key)) pageAlternativeText.Add(key, alternativeText!);
#pragma warning restore CA1864
            }
        }

        internal bool HasPage(int pageNumber) => _rolesByPage.ContainsKey(pageNumber);

        internal IReadOnlyList<string> GetRoles(
            int pageNumber,
            PdfReadPage readPage,
            MarkedContentKey key) {
            if (!_rolesByPage.TryGetValue(pageNumber, out Dictionary<MarkedContentKey, List<string>>? pageRoles)) {
                return Array.Empty<string>();
            }
            if (pageRoles.TryGetValue(key, out List<string>? exactRoles)) return exactRoles;
            if (!key.ContentStreamObjectNumber.HasValue) {
                MarkedContentKey? resolved = ResolveUniquePageContentKey(pageNumber, readPage, key.MarkedContentId);
                return resolved.HasValue && pageRoles.TryGetValue(resolved.Value, out List<string>? scopedPageContentRoles)
                    ? scopedPageContentRoles
                    : Array.Empty<string>();
            }
            if (!readPage.IsPageContentStreamObjectNumber(key.ContentStreamObjectNumber)) return Array.Empty<string>();
            return pageRoles.TryGetValue(new MarkedContentKey(null, key.MarkedContentId), out List<string>? pageContentRoles)
                ? pageContentRoles
                : Array.Empty<string>();
        }

        internal string? GetAlternativeText(
            int pageNumber,
            PdfReadPage readPage,
            MarkedContentKey key) {
            if (!_alternativeTextByPage.TryGetValue(pageNumber, out Dictionary<MarkedContentKey, string>? pageAlternativeText)) {
                return null;
            }
            if (pageAlternativeText.TryGetValue(key, out string? exact)) return exact;
            if (!key.ContentStreamObjectNumber.HasValue) {
                MarkedContentKey? resolved = ResolveUniquePageContentKey(pageNumber, readPage, key.MarkedContentId);
                return resolved.HasValue && pageAlternativeText.TryGetValue(resolved.Value, out string? scopedPageContent)
                    ? scopedPageContent
                    : null;
            }
            if (!readPage.IsPageContentStreamObjectNumber(key.ContentStreamObjectNumber)) return null;
            return pageAlternativeText.TryGetValue(new MarkedContentKey(null, key.MarkedContentId), out string? pageContent)
                ? pageContent
                : null;
        }

        private MarkedContentKey? ResolveUniquePageContentKey(
            int pageNumber,
            PdfReadPage readPage,
            int markedContentId) {
            if (!_scopedKeysByPageAndMcid.TryGetValue(pageNumber, out Dictionary<int, List<MarkedContentKey>>? pageScopedKeys) ||
                !pageScopedKeys.TryGetValue(markedContentId, out List<MarkedContentKey>? candidates)) return null;
            MarkedContentKey? result = null;
            for (int index = 0; index < candidates.Count; index++) {
                MarkedContentKey candidate = candidates[index];
                if (!readPage.IsPageContentStreamObjectNumber(candidate.ContentStreamObjectNumber)) continue;
                if (result.HasValue) return null;
                result = candidate;
            }
            return result;
        }
    }

    private readonly record struct TaggedLineMatch(
        PdfUnderstandingLine Line,
        IReadOnlyList<MarkedContentKey> MarkedContent,
        TaggedRole Role,
        int? ListOwner,
        int? ParagraphOwner);
}
