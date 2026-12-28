namespace OfficeIMO.Pdf;

internal static partial class PdfTextEditor {
    /// <summary>Searches every requested source page by page: page text, then annotations, then form fields.</summary>
    private static PdfTextMatch[] FindInSources(byte[] pdf, string text, PdfTextSearchOptions options, PdfLoadOptions? readOptions,
        Action<int, int, IReadOnlyList<PdfTextMatch>>? pageSearched, CancellationToken cancellationToken) {
        Guard.NotNull(text, nameof(text));
        if (text.Length == 0) return Array.Empty<PdfTextMatch>();
        PdfReadDocument document = PdfReadDocument.Open(pdf, PdfLoadOptions.WithArtifactText(readOptions), cancellationToken);
        PdfReadLimits limits = readOptions?.Limits ?? new PdfReadLimits();
        int[] pages = options.PageSelector is null
            ? Enumerable.Range(1, document.Pages.Count).ToArray()
            : options.PageSelector.Resolve(document.Pages.Count).Distinct().ToArray();
        // A field shown in several places has one value, so it is reported once, where it is first shown.
        var fieldsByPage = new Dictionary<int, List<(PdfFormField Field, PdfFormWidget Widget)>>();
        var unplaced = new List<PdfFormField>();
        if ((options.Sources & PdfTextSearchSources.FormFieldValues) != 0) {
            document.DemandContentExtraction("logical object");
            foreach (PdfFormField field in document.GetFormFields(cancellationToken)) {
                PdfFormWidget? widget = null;
                foreach (int page in pages) {
                    PdfFormWidget[] shown = field.Widgets.Where(item => item.PageNumber == page).ToArray();
                    if (shown.Length == 0) continue;
                    widget = shown.FirstOrDefault(static item => !item.IsHidden && !item.IsNoView) ?? shown[0];
                    break;
                }
                if (widget?.PageNumber is int pageNumber) {
                    if (!fieldsByPage.TryGetValue(pageNumber, out var onPage)) fieldsByPage.Add(pageNumber, onPage = new());
                    onPage.Add((field, widget));
                } else if (options.PageSelector is null) {
                    unplaced.Add(field);
                }
            }
        }

        var matches = new List<PdfTextMatch>();
        if ((options.Sources & PdfTextSearchSources.PageText) != 0) {
            _ = FindHits(pdf, text, options, readOptions, document: document, cancellationToken: cancellationToken,
                pageSearched: (searched, count, hits) => SearchPage(searched, count, hits.Select(static hit => hit.Match)));
        } else {
            for (int index = 0; index < pages.Length; index++) SearchPage(index + 1, pages.Length, Array.Empty<PdfTextMatch>());
        }
        return matches.ToArray();

        void SearchPage(int searched, int count, IEnumerable<PdfTextMatch> pageText) {
            cancellationToken.ThrowIfCancellationRequested();
            int first = matches.Count;
            foreach (PdfTextMatch match in pageText) Add(match);
            int pageNumber = pages[searched - 1];
            PdfReadPage page = document.Pages[pageNumber - 1];
            if ((options.Sources & PdfTextSearchSources.AnnotationText) != 0) {
                IReadOnlyList<PdfPageInteractionRegion>? regions = null;
                IReadOnlyList<PdfAnnotation> annotations = page.GetAnnotations(cancellationToken);
                foreach (PdfAnnotation annotation in annotations) {
                    // A field's widget is covered by its value, and a pop-up only shows the note it belongs to.
                    if (annotation.Subtype is "Widget" or "Popup") continue;
                    IEnumerable<string> spellings = PdfDocumentDataText.GetAnnotationTexts(annotation);
                    if (annotation.IsTextMarkup) spellings = spellings.Concat(GetCoveredText(annotation));
                    AddMatches(spellings, found => new PdfTextMatch(page, pageNumber, found, annotation));
                }

                IEnumerable<string> GetCoveredText(PdfAnnotation annotation) {
                    regions ??= PdfPageInteractionMap.CreateMarkupTextRegions(page, annotations, cancellationToken);
                    yield return PdfPageInteractionMap.GetMarkupText(page, regions, annotation, cancellationToken);
                }
            }
            if (fieldsByPage.TryGetValue(pageNumber, out var fields)) {
                foreach ((PdfFormField field, PdfFormWidget widget) in fields) AddFieldMatches(field, found => new PdfTextMatch(page, pageNumber, found, field, widget));
            }
            if (searched == count) {
                foreach (PdfFormField field in unplaced) AddFieldMatches(field, found => new PdfTextMatch(null, 0, found, field, null));
            }
            pageSearched?.Invoke(searched, count, matches.GetRange(first, matches.Count - first));
        }

        void AddFieldMatches(PdfFormField field, Func<string, PdfTextMatch> create) {
            foreach (IReadOnlyList<string> spellings in PdfDocumentDataText.GetValueTexts(field)) AddMatches(spellings, create);
        }

        // The first text with matches answers for the others, so one passage is not reported again for its rich or covered copy.
        void AddMatches(IEnumerable<string> spellings, Func<string, PdfTextMatch> create) {
            foreach (string spelling in spellings) {
                bool any = false;
                foreach (string found in FindInText(spelling, text, options, cancellationToken)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    Add(create(found));
                    any = true;
                }
                if (any) return;
            }
        }

        void Add(PdfTextMatch match) {
            if (matches.Count >= limits.MaxTextSearchMatches)
                throw PdfReadLimit.Exceeded(nameof(limits.MaxTextSearchMatches), limits.MaxTextSearchMatches, matches.Count + 1L);
            matches.Add(match);
        }
    }

    /// <summary>Finds occurrences that do not overlap, in text order, by the same rules as page text.</summary>
    private static IEnumerable<string> FindInText(string source, string text, PdfTextSearchOptions options, CancellationToken cancellationToken) {
        StringComparison comparison = options.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        int acceptedEnd = 0;
        foreach ((int start, int end) in PdfTextSearchNormalization.FindSourceRangesInOrder(source, text, comparison)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (start < acceptedEnd || options.WholeWords && !HasWordBoundaries(source, start, end - start)) continue;
            acceptedEnd = end;
            yield return PdfTextSearchNormalization.NormalizeQuery(source.Substring(start, end - start));
        }
    }

    private static bool SearchesOtherSources(PdfTextSearchOptions? options) => options is not null && options.Sources != PdfTextSearchSources.PageText;

    private static void RequirePageTextSource(PdfTextSearchOptions? options) {
        if (SearchesOtherSources(options))
            throw new NotSupportedException("Only page text can be replaced by a text edit. Change form fields through PdfDocument.Forms and annotations through PdfDocument.Annotations.");
    }

    private static void RequirePageTextMatch(PdfTextMatch match) {
        if (match.Source != PdfTextSearchSources.PageText)
            throw new NotSupportedException("The match is in " + (match.Source == PdfTextSearchSources.FormFieldValues ? "a form field value" : "an annotation")
                + ", which a page text edit cannot change. Use PdfDocument.Forms or PdfDocument.Annotations instead.");
    }
}
