using System.Text.RegularExpressions;

namespace OfficeIMO.Pdf;

internal static partial class PdfRedactionPlanner {
    /// <summary>Derives reviewable redaction rectangles from literal text, bounded regex, logical element kinds, and AcroForm field names.</summary>
    public static PdfRedactionPlan Search(byte[] pdf, PdfRedactionSearchOptions search, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? readOptions = null, PdfRedactionReadPages? readPages = null, System.Threading.CancellationToken cancellationToken = default) {
        search = PdfOperationCancellation.Bind(search, createWhenNull: false, cancellationToken)!;
        Guard.NotNull(search, nameof(search));
        if (search.Entities.Count > 0) {
            search = (PdfRedactionSearchOptions)((IPdfOperationCancellation)search).CloneForOperation();
            search.EntitySearch = new PdfRedactionEntitySearch(search.Entities, search.MinimumConfidence);
        }
        try {
            return SearchCore(pdf, search, layoutOptions, readOptions, readPages);
        } catch (PdfUnsupportedTextMappingException error) {
            return CreateUnsupportedTextMappingPlan(pdf, error, readOptions,
                "redaction-search-text-mapping-unsupported", search.EntitySearch, search.CancellationToken);
        }
    }

    private static PdfRedactionPlan SearchCore(byte[] pdf, PdfRedactionSearchOptions search, PdfTextLayoutOptions? layoutOptions, PdfLoadOptions? readOptions, PdfRedactionReadPages? readPages) {
        Guard.NotNull(pdf, nameof(pdf)); Guard.NotNull(search, nameof(search));
        search.CancellationToken.ThrowIfCancellationRequested();
        if (search.RegexTimeout <= TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(search), "Regex timeout must be positive.");
        if (search.MaxCandidates <= 0) throw new ArgumentOutOfRangeException(nameof(search), "Maximum candidates must be positive.");
        if (search.TextSelection is < PdfRedactionTextSelection.LogicalBlocks or > PdfRedactionTextSelection.MatchedGlyphs)
            throw new ArgumentOutOfRangeException(nameof(search), "Text selection must identify a supported policy.");
        if (search.ContentScope is < PdfRedactionContentScope.TextOnly or > PdfRedactionContentScope.TextAndUnderlay)
            throw new ArgumentOutOfRangeException(nameof(search), "Content scope must identify a supported policy.");
        if (search.TextSelection == PdfRedactionTextSelection.MatchedGlyphs && search.LogicalElementKinds.Count > 0)
            throw new ArgumentException("Logical-kind criteria select complete blocks and cannot be combined with matched-glyph selection.", nameof(search));
        if (search.LiteralText.Any(string.IsNullOrWhiteSpace))
            throw new ArgumentException("Literal search criteria must contain text.", nameof(search));
        Regex[] expressions = search.RegularExpressions.Select(pattern => new Regex(pattern, search.RegexOptions, search.RegexTimeout)).ToArray();
        if (search.EntitySearch is null && search.LiteralText.Count == 0 && expressions.Length == 0 && search.FormFieldNames.Count == 0 && search.LogicalElementKinds.Count == 0) throw new ArgumentException("At least one redaction search criterion is required.", nameof(search));

        // Redaction searches every painted glyph, including headers and footers omitted by reading defaults.
        readOptions = PdfLoadOptions.WithArtifactText(readOptions);
        PdfReadDocument readDocument = PdfReadDocument.Open(pdf, readOptions, search.CancellationToken);
        search = search.BindPages(readDocument.Pages.Count);
        var reading = new PdfRedactionSearchReading(readDocument);
        if (search.TextSelection == PdfRedactionTextSelection.MatchedGlyphs)
            return SearchMatchedGlyphs(pdf, reading, search, expressions, layoutOptions, readOptions, readPages);
        PdfDocumentReadResult logical = PdfDocumentReadResult.From(readDocument, layoutOptions, search.CancellationToken);
        reading.Logical = logical;
        search.CancellationToken.ThrowIfCancellationRequested();
        StringComparison comparison = search.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        var areas = new List<PdfRedactionArea>(); var keys = new HashSet<string>(StringComparer.Ordinal);
        var blocks = new List<PdfRedactionBlockCandidate>();
        var blockKeys = new Dictionary<(int, double, double, double, double), PdfRedactionBlockCandidate>();
        void AddBlock(PdfRedactionBlockCandidate block) {
            var key = (block.PageNumber, block.Bounds.Left, block.Bounds.Bottom, block.Bounds.Right, block.Bounds.Top);
            if (blockKeys.TryGetValue(key, out var existing)) {
                existing.IncludeLayer(block);
                if (search.EntitySearch?.Resolve(block.Label).Count > 0) existing.AddLabel(block.Label);
            } else {
                blockKeys.Add(key, block);
                if (blocks.Count >= search.MaxCandidates) throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxCandidates", search.MaxCandidates, message: "Redaction search exceeded the configured candidate limit.");
                blocks.Add(block);
            }
        }
        var workBudget = new PdfRedactionSearchWorkBudget("search planning", readDocument.Pages.Count);
        IReadOnlyList<PdfLogicalTextBlock> textBlocks = logical.TextBlocks;
        Dictionary<int, string> wrappedLiterals = MatchLiteralsAcrossBlocks(textBlocks, search.LiteralText, comparison, workBudget,
            index => search.SearchedPages.Count == 0 || search.SearchedPages.Contains(textBlocks[index].PageNumber), search.CancellationToken,
            readOptions?.Limits.MaxTextSearchFlowComparisons ?? PdfReadLimits.DefaultMaxTextSearchFlowComparisons);
        for (int blockIndex = 0; blockIndex < textBlocks.Count; blockIndex++) {
            PdfLogicalTextBlock block = textBlocks[blockIndex];
            search.CancellationToken.ThrowIfCancellationRequested();
            if (search.SearchedPages.Count > 0 && !search.SearchedPages.Contains(block.PageNumber)) continue;
            string? criterion = MatchText(block, search, expressions, comparison, workBudget) ??
                (wrappedLiterals.TryGetValue(blockIndex, out string? wrappedCriterion) ? wrappedCriterion : null);
            if (criterion is null) continue;
            PdfTextSpanBounds bounds = GetTextBlockBounds(block, logical.Pages[block.PageNumber - 1]);
            AddBlock(new PdfRedactionBlockCandidate(block.PageNumber, bounds, criterion, block.Spans));
        }
        int[] tablePages = textBlocks.Where(static block => block.IsTableContent)
            .Select(static block => block.PageNumber)
            .Where(page => search.SearchedPages.Count == 0 || search.SearchedPages.Contains(page))
            .Distinct().ToArray();
        var embeddedBreakSpans = new Dictionary<int, PdfTextSpan[]>();
        var letterSpacedPages = new List<int>();
        if (search.LiteralText.Count > 0 || expressions.Length > 0 || search.EntitySearch != null) {
            for (int pageNumber = 1; pageNumber <= readDocument.Pages.Count; pageNumber++) {
                if (search.SearchedPages.Count > 0 && !search.SearchedPages.Contains(pageNumber)) continue;
                IReadOnlyList<PdfTextSpan> pageSpans = readDocument.Pages[pageNumber - 1].GetTextSpans(search.CancellationToken);
                if (PdfTextEditor.HasLetterSpacedWords(pageSpans)) letterSpacedPages.Add(pageNumber);
                PdfTextSpan[] withBreaks = pageSpans
                    .Where(static span => span.EmbeddedLineBreakCounts?.Any(static count => count > 0) == true).ToArray();
                if (withBreaks.Length > 0) embeddedBreakSpans[pageNumber] = withBreaks;
            }
        }
        int[] nativePages = tablePages.Concat(embeddedBreakSpans.Keys).Distinct().ToArray();
        if (nativePages.Length > 0 && search.LiteralText.Count > 0) {
            var nativeOptions = new PdfTextSearchOptions { MatchCase = search.MatchCase, IncludeTextRenderingMode3 = true, PageSelector = OfficePageSelector.From(nativePages) };
            foreach (string literal in search.LiteralText) {
                search.CancellationToken.ThrowIfCancellationRequested();
                foreach ((PdfTextMatch hit, PdfTextSpan[][] hitLines, bool isLetterSpaced) in PdfTextEditor.FindMatchedLines(pdf, literal, nativeOptions, readOptions, workBudget, readDocument, search.CancellationToken)) {
                    if (isLetterSpaced) continue;
                    PdfReadPage page = readDocument.Pages[hit.PageNumber - 1];
                    PdfSelectionQuad visual = hit.VisualBounds;
                    PdfVisualBounds whole = page.TransformVisualBoundsToUser(visual.Left, visual.Top, visual.Right, visual.Bottom);
                    bool tableHit = hit.VisualLineBounds.Count > 1 &&
                        textBlocks.Any(block => block.PageNumber == hit.PageNumber && block.IsTableContent &&
                            Intersects(GetTextBlockBounds(block, logical.Pages[hit.PageNumber - 1]), whole));
                    bool embeddedBreakHit = embeddedBreakSpans.TryGetValue(hit.PageNumber, out PdfTextSpan[]? sourceSpans) &&
                        sourceSpans.Any(span => Intersects(PdfTextSpanGeometry.GetRedactionBounds(span), whole));
                    if (!tableHit && !embeddedBreakHit) continue;
                    for (int lineIndex = 0; lineIndex < hit.VisualLineBounds.Count; lineIndex++) {
                        PdfSelectionQuad line = hit.VisualLineBounds[lineIndex];
                        PdfVisualBounds bounds = page.TransformVisualBoundsToUser(line.Left, line.Top, line.Right, line.Bottom);
                        AddBlock(new PdfRedactionBlockCandidate(hit.PageNumber, new PdfTextSpanBounds(bounds.Left, bounds.Top, bounds.Right, bounds.Bottom),
                            "literal:" + literal, hitLines[Math.Min(lineIndex, hitLines.Length - 1)]));
                    }
                }
            }
        }
        if (letterSpacedPages.Count > 0) {
            foreach (PdfRedactionBlockCandidate spaced in PdfTextEditor.FindLetterSpacedBlockCandidates(pdf, search, expressions, letterSpacedPages.ToArray(), readOptions, workBudget, readDocument)) AddBlock(spaced);
        }
        foreach (PdfRedactionBlockCandidate hidden in PdfTextEditor.FindHiddenLayerBlockCandidates(pdf, readDocument, search, expressions, readOptions, workBudget)) AddBlock(hidden);
        IReadOnlyList<PdfDiagnosticFinding> selectionFindings = Array.Empty<PdfDiagnosticFinding>();
        if (blocks.Count > 0) {
            if (search.EntitySearch != null) {
                foreach (var block in blocks) block.CombineLabels(search.EntitySearch);
            }
            foreach (PdfRedactionArea area in PdfTextEditor.SelectBlockGlyphs(reading, blocks, search, workBudget, out selectionFindings)) {
                AddArea(areas, keys, area, search.MaxCandidates, area.ContentScope);
            }
        }
        PdfRedactionSearchCriteria? textCriteria = AddAnnotationOnlyAreas(readDocument, search,
            PdfRedactionSearchCriteria.Create(search.LiteralText, expressions, search.MatchCase, search.SearchedPages.Count == 0, search.SearchedPages.ToArray(), search.EntitySearch), areas, keys);
        var requestedFields = new HashSet<string>(search.FormFieldNames, StringComparer.Ordinal);
        foreach (PdfLogicalFormWidget widget in logical.FormWidgets) {
            search.CancellationToken.ThrowIfCancellationRequested();
            if (search.SearchedPages.Count > 0 && !search.SearchedPages.Contains(widget.PageNumber)) continue;
            if (widget.FieldName is not null && requestedFields.Contains(widget.FieldName)) AddArea(areas, keys, new PdfRedactionArea(widget.PageNumber, widget.X1, widget.Y1, widget.Width, widget.Height, "field:" + widget.FieldName), search.MaxCandidates, search.ContentScope);
        }
        if (areas.Count > 0 && textCriteria is not null) {
            // Earlier areas were made before the affected fields were known.
            for (int index = 0; index < areas.Count; index++) areas[index] = areas[index].WithSearchCriteria(textCriteria);
        }
        if (areas.Count == 0) return new PdfRedactionPlan(PdfInspector.Preflight(pdf, readOptions, search.CancellationToken), Array.Empty<PdfRedactionArea>(), Array.Empty<PdfRedactionMatch>(), NoMatchFindings(pdf, readDocument, search).Concat(selectionFindings).ToArray(), DescribeCriteria(search), PdfRedactionPlan.ComputeSourceSha256(pdf), PdfRedactionPlan.CapturePageIdentities(readDocument, Array.Empty<PdfRedactionArea>()), searchMatchCase: search.MatchCase, searchRegexOptions: search.RegexOptions, searchRegexTimeout: search.RegexTimeout, searchPageNumbers: search.SearchedPages.ToArray(), entitySearch: search.EntitySearch);
        PdfRedactionPlan planned = PlanSearched(pdf, areas.Select(area => area.WithSearchCriteria(textCriteria)), layoutOptions, readOptions, reading, readPages, search.CancellationToken);
        search.CancellationToken.ThrowIfCancellationRequested();
        return new PdfRedactionPlan(planned.Preflight, planned.Areas, planned.Matches, planned.Findings.Concat(selectionFindings).ToArray(), DescribeCriteria(search), planned.SourceSha256, planned.PageIdentities, planned.ReviewedTextObjectScopes, search.MatchCase, search.RegexOptions, search.RegexTimeout, alternateTextSections: planned.AlternateTextSections, alternateTextPlacements: planned.AlternateTextPlacements) { ClearedFields = planned.ClearedFields };
    }

    private static PdfRedactionPlan PlanSearched(byte[] pdf, IEnumerable<PdfRedactionArea> areas, PdfTextLayoutOptions? layoutOptions,
        PdfLoadOptions? readOptions, PdfRedactionSearchReading reading, PdfRedactionReadPages? readPages, CancellationToken cancellationToken) =>
        Plan(pdf, areas, layoutOptions, readOptions, PlanPurpose.Review, cancellationToken, reading, readPages: readPages);

    // A note on a page with no text match can still hold the searched word. The area gives that page a place
    // in the plan, so the annotation is listed for review, without painting anything or touching page content.
    private static PdfRedactionSearchCriteria? AddAnnotationOnlyAreas(PdfReadDocument document, PdfRedactionSearchOptions search, PdfRedactionSearchCriteria? criteria,
        List<PdfRedactionArea> areas, HashSet<string> keys) {
        if (criteria is null) return null;
        var searched = new[] { criteria };
        var detected = new Dictionary<(string, double), PdfRedactionEntity>();
        if (search.EntitySearch != null) criteria.OnEntity = item => detected[(item.Scheme, item.Confidence)] = item;
        var pageEvidence = new Dictionary<int, List<PdfRedactionEntity>>();
        IReadOnlyList<PdfRedactionEntity> TakeEntities() {
            var result = detected.Values.ToArray();
            detected.Clear();
            return result;
        }
        void Record(int page, IReadOnlyList<PdfRedactionEntity> items) {
            if (items.Count == 0) return;
            if (!pageEvidence.TryGetValue(page, out var list)) pageEvidence.Add(page, list = new());
            list.AddRange(items);
        }
        for (int pageNumber = 1; pageNumber <= document.Pages.Count; pageNumber++) {
            search.CancellationToken.ThrowIfCancellationRequested();
            if (search.SearchedPages.Count > 0 && !search.SearchedPages.Contains(pageNumber)) continue;
            bool hasArea = areas.Any(area => area.PageNumber == pageNumber);
            if (hasArea && search.EntitySearch == null) continue;
            PdfReadPage page = document.Pages[pageNumber - 1];
            PdfAnnotation? carrier = null;
            foreach (var annotation in page.GetAnnotationsForContentSafety()) {
                if (!PdfRedactionApplier.CarriesSearchedText(document.Objects, page.ObjectNumber, annotation, searched, document.ReadOptions.Limits)) continue;
                carrier ??= annotation;
                if (search.EntitySearch == null) break;
            }
            if (search.EntitySearch != null) Record(pageNumber, TakeEntities());
            if (carrier is null || hasArea) continue;
            bool hasRectangle = carrier.HasReadableRectangle && carrier.Width > 0D && carrier.Height > 0D;
            AddArea(areas, keys, new PdfRedactionArea(pageNumber, hasRectangle ? carrier.X1 : 0D, hasRectangle ? carrier.Y1 : 0D,
                hasRectangle ? carrier.Width : 1D, hasRectangle ? carrier.Height : 1D, "annotation", PdfRedactionContentScope.TextOnly)
                .WithGlyphSelection(new PdfRedactionGlyphSelection(Array.Empty<PdfRedactionSelectedGlyph>(), isHiddenOnly: true, isCompleteBlock: true))
                .WithSearchCriteria(criteria), search.MaxCandidates, PdfRedactionContentScope.TextOnly);
        }

        // Form fields can be the only place a page holds the word, so they earn a page its place in the plan too.
        var searchedPages = new HashSet<int>(search.SearchedPages.Count > 0 ? search.SearchedPages : Enumerable.Range(1, document.Pages.Count));
        detected.Clear();
        PdfRedactionFormAnalysis forms = PdfRedactionApplier.AnalyzeFormFields(document.Objects, document.CatalogDictionary,
            document.Pages.Select(static page => page.ObjectNumber).ToArray(), searched, searchedPages, criteria.CoversAllPages, document.ReadOptions.Limits,
            search.EntitySearch == null ? null : TakeEntities);
        foreach (PdfRedactionAffectedField field in forms.Fields) {
            if (field.Pages.Count == 0) {
                foreach (var item in field.Entities) detected[(item.Scheme, item.Confidence)] = item;
            }
            foreach (int pageNumber in field.Pages) {
                Record(pageNumber, field.Entities);
                if (areas.Any(area => area.PageNumber == pageNumber)) continue;
                AddArea(areas, keys, new PdfRedactionArea(pageNumber, 0D, 0D, 1D, 1D, "field-value", PdfRedactionContentScope.TextOnly)
                    .WithGlyphSelection(new PdfRedactionGlyphSelection(Array.Empty<PdfRedactionSelectedGlyph>(), isHiddenOnly: true, isCompleteBlock: true))
                    .WithSearchCriteria(criteria), search.MaxCandidates, PdfRedactionContentScope.TextOnly);
            }
        }
        var metadata = PdfRedactionApplier.SearchMetadataHolders(document.Objects, document.CatalogDictionary, document.TrailerRaw,
            document.Pages.Select(static page => page.ObjectNumber).ToArray(), searched, document.ReadOptions.Limits, search.CancellationToken);
        var navigation = PdfRedactionNavigation.Search(document.Objects, document.CatalogDictionary, searched, search.CancellationToken);
        if (areas.Count == 0 && document.Pages.Count > 0 && (metadata.Owners.Count > 0 || metadata.Info || forms.XfaHoldsSearch || forms.Fields.Count > 0 || navigation.Titles.Count > 0 || navigation.DestinationMatch)) {
            int page = search.SearchedPages.Count > 0 ? search.SearchedPages.Min() : 1;
            AddArea(areas, keys, new PdfRedactionArea(page, 0D, 0D, 1D, 1D, "document-data", PdfRedactionContentScope.TextOnly)
                .WithGlyphSelection(new PdfRedactionGlyphSelection(Array.Empty<PdfRedactionSelectedGlyph>(), isHiddenOnly: true, isCompleteBlock: true))
                .WithSearchCriteria(criteria), search.MaxCandidates, PdfRedactionContentScope.TextOnly);
        }
        criteria.OnEntity = null;
        if (search.EntitySearch != null && areas.Count > 0) {
            // Any approved area can trigger document cleanup and cleanup on its own page.
            var shared = TakeEntities();
            for (int i = 0; i < areas.Count; i++) {
                if (pageEvidence.TryGetValue(areas[i].PageNumber, out var items)) {
                    areas[i] = areas[i].WithRelatedEntities(items);
                }
                if (shared.Count > 0) areas[i] = areas[i].WithRelatedEntities(shared);
            }
        }
        return criteria.WithAffectedFields(forms.Fields.Select(static field => field.Name));
    }

    private static PdfDiagnosticFinding[] NoMatchFindings(byte[] pdf, PdfReadDocument document,
        PdfRedactionSearchOptions search) {
        var plan = new PdfRedactionPlan(PdfInspector.Preflight(pdf, document.ReadOptions, search.CancellationToken),
            Array.Empty<PdfRedactionArea>(), Array.Empty<PdfRedactionMatch>(), Array.Empty<PdfDiagnosticFinding>(), DescribeCriteria(search),
            PdfRedactionPlan.ComputeSourceSha256(pdf), searchMatchCase: search.MatchCase, searchRegexOptions: search.RegexOptions, searchRegexTimeout: search.RegexTimeout,
            searchPageNumbers: search.SearchedPages.ToArray(), entitySearch: search.EntitySearch);
        if ((plan.Preflight.Probe.HasBookmarks || plan.Preflight.Probe.HasOpenActions) && !PdfRedactionNavigation.CanPlanNavigation(document, search.CancellationToken))
            return new[] { new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error, "redaction-navigation-unsupported", "PDF navigation contains an unsupported action or destination and cannot be preserved safely.") };
        IReadOnlyList<PdfRedactionVerificationIssue> residue = PdfRedactionApplier.FindSearchResidue(pdf, plan, document.ReadOptions, search.CancellationToken);
        if (residue.Any(static issue => issue.Marker == "UndecodableStream"))
            return new[] { new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error, "redaction-search-undecodable-stream", "The PDF holds a stream that cannot be decoded, so searched text cannot be proven absent.") };
        return residue.Count > 0
            ? new[] { new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error, "redaction-search-unplanned-residue", "The PDF holds searched text outside live search matches. No verified result can be returned.") }
            : new[] { new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Information, "redaction-search-no-matches", "No content matched the requested redaction search criteria.") };
    }

    private static string? MatchText(PdfLogicalTextBlock block, PdfRedactionSearchOptions search, Regex[] expressions, StringComparison comparison, PdfRedactionSearchWorkBudget workBudget) {
        if (search.EntitySearch is { } entities) {
            workBudget.Charge(block.Text.Length);
            var matches = entities.Find(block.Text, search.CancellationToken);
            if (matches.Count > 0) return entities.Register(matches);
        }
        for (int i = 0; i < search.LiteralText.Count; i++) {
            workBudget.ChargeTextScan(block.Text, search.LiteralText[i]);
            if (ContainsText(block.Text, search.LiteralText[i], comparison)) return "literal:" + search.LiteralText[i];
        }
        for (int i = 0; i < expressions.Length; i++) if (workBudget.IsMatch(expressions[i], block.Text)) return "regex:" + search.RegularExpressions[i];
        return search.LogicalElementKinds.Contains(block.Kind) ? "logical-kind:" + block.Kind.ToString() : null;
    }

    private static void AddArea(List<PdfRedactionArea> areas, HashSet<string> keys, PdfRedactionArea area, int maximumCandidates,
        PdfRedactionContentScope contentScope = PdfRedactionContentScope.TextAndUnderlay) {
        string key = area.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" + area.X.ToString("R", System.Globalization.CultureInfo.InvariantCulture) + ":" + area.Y.ToString("R", System.Globalization.CultureInfo.InvariantCulture) + ":" + area.Width.ToString("R", System.Globalization.CultureInfo.InvariantCulture) + ":" + area.Height.ToString("R", System.Globalization.CultureInfo.InvariantCulture);
        if (keys.Add(key)) {
            if (areas.Count >= maximumCandidates) throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxCandidates", maximumCandidates, message: "Redaction search exceeded the configured candidate limit.");
            areas.Add(area.WithPolicies(contentScope, area.AppearanceMode));
        }
    }
    private static string[] DescribeCriteria(PdfRedactionSearchOptions search) => search.LiteralText.Select(value => "literal:" + value).Concat(search.RegularExpressions.Select(value => "regex:" + value)).Concat(search.Entities.Select(value => "entity:" + value)).Concat(search.FormFieldNames.Select(value => "field:" + value)).Concat(search.LogicalElementKinds.Select(value => "logical-kind:" + value.ToString())).ToArray();
    private static bool ContainsText(string text, string value, StringComparison comparison) =>
        PdfTextSearchNormalization.Contains(text, value, comparison);

    private static bool Intersects(PdfTextSpanBounds block, PdfVisualBounds match) =>
        block.Left < match.Right && block.Right > match.Left &&
        block.Bottom < match.Bottom && block.Top > match.Top;

    /// <summary>
    /// Finds literal occurrences across logical blocks in the same geometric text flow. The editor's
    /// line-flow builder owns rotation, column separation, and nearest-line ordering for both paths.
    /// Returns the criterion label for every participating block index.
    /// </summary>
    internal static Dictionary<int, string> MatchLiteralsAcrossBlocks(IReadOnlyList<PdfLogicalTextBlock> blocks, IEnumerable<string> literals,
        StringComparison comparison, PdfRedactionSearchWorkBudget workBudget, Func<int, bool> includeBlock, CancellationToken cancellationToken,
        int maxFlowComparisons = PdfReadLimits.DefaultMaxTextSearchFlowComparisons) {
        var matches = new Dictionary<int, string>();
        string[] requestedLiterals = literals as string[] ?? literals.ToArray();
        if (requestedLiterals.Length == 0) return matches;
        List<int[]> flows = BuildLogicalSearchFlows(blocks, includeBlock, maxFlowComparisons, cancellationToken);
        foreach (string literal in requestedLiterals) {
            int queryLength = PdfTextSearchNormalization.NormalizeQuery(literal).Length;
            foreach (int[] flow in flows) {
                for (int first = 0; first < flow.Length; first++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int firstIndex = flow[first];
                    if (string.IsNullOrEmpty(blocks[firstIndex].Text)) continue;
                    int firstEnd = blocks[firstIndex].Text.Length;
                    var combined = new System.Text.StringBuilder(blocks[firstIndex].Text);
                    int followingLength = 0;
                    for (int last = first + 1; last < flow.Length; last++) {
                        int lastIndex = flow[last];
                        combined.Append('\n');
                        int lastStart = combined.Length;
                        combined.Append(blocks[lastIndex].Text);
                        string joined = combined.ToString();
                        workBudget.ChargeTextScan(joined, literal);
                        bool spansRun = PdfTextSearchNormalization.FindSourceRanges(joined, literal, comparison)
                            .Any(range => range.Start < firstEnd && range.End > lastStart);
                        if (spansRun) {
                            for (int position = first; position <= last; position++) {
                                int index = flow[position];
                                if (!matches.ContainsKey(index)) matches.Add(index, "literal:" + literal);
                            }
                            break;
                        }
                        // A match starting in the first block and ending past this run contains every following
                        // block's visible characters (less at most one joined line-end hyphen).
                        followingLength += Math.Max(0, blocks[lastIndex].Text.Count(static character => !char.IsWhiteSpace(character)) - 1);
                        if (followingLength + 2 > queryLength) break;
                    }
                }
            }
        }
        return matches;
    }

    private static List<int[]> BuildLogicalSearchFlows(IReadOnlyList<PdfLogicalTextBlock> blocks,
        Func<int, bool> includeBlock, int maxFlowComparisons, CancellationToken cancellationToken) {
        var flows = new List<int[]>();
        var comparisonsByPage = new Dictionary<int, long>();
        foreach (IGrouping<(int PageNumber, PdfLogicalContentSourceKind SourceKind), int> group in Enumerable.Range(0, blocks.Count)
                     .Where(index => blocks[index].Spans.Count > 0 ||
                         blocks[index].FontSize > 0D && blocks[index].XEnd > blocks[index].XStart)
                     .GroupBy(index => (blocks[index].PageNumber, blocks[index].SourceKind))) {
            cancellationToken.ThrowIfCancellationRequested();
            int[] indexes = group.ToArray();
            if (!indexes.Any(includeBlock)) continue;
            var lines = indexes.Select(index => {
                PdfLogicalTextBlock block = blocks[index];
                List<PdfTextSpan> spans = block.Spans.Count > 0
                    ? block.Spans.ToList()
                    : new List<PdfTextSpan> { new(block.Text, string.Empty, block.FontSize,
                        block.XStart, block.BaselineY, block.XEnd - block.XStart) };
                return new TextLayoutEngine.TextLine(block.BaselineY, block.XStart, block.XEnd,
                    block.Text, spans);
            }).ToList();
            comparisonsByPage.TryGetValue(group.Key.PageNumber, out long comparisons);
            List<int[]> groupedFlows = PdfTextEditor.BuildSearchFlows(lines, maxFlowComparisons, ref comparisons);
            comparisonsByPage[group.Key.PageNumber] = comparisons;
            foreach (int[] flow in groupedFlows) {
                var eligible = new List<int>();
                foreach (int line in flow) {
                    int index = indexes[line];
                    if (!includeBlock(index) || blocks[index].IsTableContent) {
                        if (eligible.Count > 0) flows.Add(eligible.ToArray());
                        eligible.Clear();
                    } else {
                        eligible.Add(index);
                    }
                }
                if (eligible.Count > 0) flows.Add(eligible.ToArray());
            }
        }
        return flows;
    }
}
