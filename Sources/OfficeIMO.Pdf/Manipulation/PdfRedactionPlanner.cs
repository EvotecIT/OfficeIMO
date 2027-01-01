namespace OfficeIMO.Pdf;

/// <summary>Builds redaction impact previews without modifying the PDF.</summary>
internal static partial class PdfRedactionPlanner {
    private const double DefaultTextHeight = 12D;

    private enum PlanPurpose {
        /// <summary>A plan that can be shown, applied and compared with the result, so it covers every page.</summary>
        Review,
        /// <summary>The input of a redaction that is applied at once. Nothing compares its page identities, so a page without an area is read only for text without a readable mapping.</summary>
        Removal,
        /// <summary>The input of a text edit, which rewrites only the pages with an area.</summary>
        TextRemoval,
        /// <summary>A check of rewritten output, read only for its matches and findings.</summary>
        Verification
    }

    /// <summary>Plans redaction impact for bounded rectangle or exact path geometry.</summary>
    public static PdfRedactionPlan Plan(byte[] pdf, IEnumerable<PdfRedactionArea> areas, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null, PdfRedactionReadPages? readPages = null, CancellationToken cancellationToken = default) {
        return Plan(pdf, areas, layoutOptions, options, PlanPurpose.Review, cancellationToken, readPages: readPages);
    }

    /// <summary>Plans a redaction that is applied at once. The plan has no page identities to compare the result with.</summary>
    internal static PdfRedactionPlan PlanRemoval(byte[] pdf, PdfRedactionArea[] areas, PdfTextLayoutOptions? layoutOptions, PdfLoadOptions? options,
        PdfRedactionReadPages? readPages, CancellationToken cancellationToken) =>
        Plan(pdf, areas, layoutOptions, options, PlanPurpose.Removal, cancellationToken, readPages: readPages);

    /// <summary>Plans the removal of text by a text edit. The plan has no page identities to verify a redaction with.</summary>
    internal static PdfRedactionPlan PlanTextRemoval(byte[] pdf, PdfRedactionArea[] areas, PdfTextLayoutOptions? layoutOptions, PdfLoadOptions? options,
        PdfDocumentPreflight? preflight, CancellationToken cancellationToken) =>
        Plan(pdf, areas, layoutOptions, options, PlanPurpose.TextRemoval, cancellationToken, preflight: preflight);

    private static PdfRedactionPlan CreateUnsupportedTextMappingPlan(byte[] pdf, PdfUnsupportedTextMappingException error,
        PdfLoadOptions? options, string code, PdfRedactionEntitySearch? entitySearch, CancellationToken cancellationToken) =>
        new(PdfInspector.Preflight(pdf, options, cancellationToken), Array.Empty<PdfRedactionArea>(),
            Array.Empty<PdfRedactionMatch>(), new[] { new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error, code,
                entitySearch == null ? error.Message : "Text cannot be searched safely because a font mapping is unsupported.") },
            Array.Empty<string>(), PdfRedactionPlan.ComputeSourceSha256(pdf), entitySearch: entitySearch);

    internal static PdfRedactionPlan PlanForVerification(byte[] pdf, IEnumerable<PdfRedactionArea> areas, PdfLoadOptions? options,
        PdfDocumentPreflight? preflight = null, PdfReadDocument? document = null, PdfRedactionReadPages? readPages = null, CancellationToken cancellationToken = default) {
        return Plan(pdf, areas, layoutOptions: null, options, PlanPurpose.Verification, cancellationToken,
            document is null ? null : new PdfRedactionSearchReading(document), preflight, readPages);
    }

    private static PdfRedactionPlan Plan(
        byte[] pdf,
        IEnumerable<PdfRedactionArea> areas,
        PdfTextLayoutOptions? layoutOptions,
        PdfLoadOptions? options,
        PlanPurpose purpose,
        CancellationToken cancellationToken,
        PdfRedactionSearchReading? searched = null,
        PdfDocumentPreflight? preflight = null,
        PdfRedactionReadPages? readPages = null) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(areas, nameof(areas));
        cancellationToken.ThrowIfCancellationRequested();
        PdfRedactionArea[] areaArray = areas.ToArray();
        if (areaArray.Length == 0) {
            throw new ArgumentException("At least one redaction area is required.", nameof(areas));
        }

        try {
            return PlanCore(pdf, areaArray, layoutOptions, options, purpose, cancellationToken, searched, preflight, readPages);
        } catch (PdfUnsupportedTextMappingException error) {
            return CreateUnsupportedTextMappingPlan(pdf, error, options,
                "redaction-source-text-mapping-unsupported",
                areaArray.Select(static area => area.SearchCriteria?.Entities).FirstOrDefault(static search => search != null), cancellationToken);
        }
    }

    private static PdfRedactionPlan PlanCore(
        byte[] pdf,
        PdfRedactionArea[] areaArray,
        PdfTextLayoutOptions? layoutOptions,
        PdfLoadOptions? options,
        PlanPurpose purpose,
        CancellationToken cancellationToken,
        PdfRedactionSearchReading? searched = null,
        PdfDocumentPreflight? preflight = null,
        PdfRedactionReadPages? readPages = null) {
        cancellationToken.ThrowIfCancellationRequested();
        preflight ??= PdfInspector.Preflight(pdf, options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        var findings = new List<PdfDiagnosticFinding>();
        if (!preflight.CanReadLogicalObjects) {
            foreach (string message in preflight.GetCapabilityDiagnostics(PdfPreflightCapability.ReadLogicalObjects)) {
                findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error, "redaction-plan-blocked", message));
            }

            return new PdfRedactionPlan(
                preflight,
                areaArray,
                Array.Empty<PdfRedactionMatch>(),
                findings.AsReadOnly(),
                searchCriteria: null,
                PdfRedactionPlan.ComputeSourceSha256(pdf));
        }

        options = PdfLoadOptions.WithArtifactText(options);
        searched ??= new PdfRedactionSearchReading(PdfReadDocument.Open(pdf, options, cancellationToken));
        PdfReadDocument readDocument = searched.Document;
        cancellationToken.ThrowIfCancellationRequested();
        bool verifies = purpose == PlanPurpose.Verification;
        if (!verifies) areaArray = CoverUnderlayBelowInvisibleText(readDocument, areaArray, findings, cancellationToken);
        IReadOnlyCollection<string> clearedFields = PdfRedactionPlan.FindClearedFields(readDocument, areaArray);
        var nestedPathPrimitivesByPage = new Dictionary<int, IReadOnlyList<PdfPageVisualPrimitive>>();
        IReadOnlyList<string> pageIdentities = Array.Empty<string>();
        IReadOnlyList<IReadOnlyList<PdfRedactionTextObjectScope>> reviewedTextObjectScopes = Array.Empty<IReadOnlyList<PdfRedactionTextObjectScope>>();
        // A verification plan is read only for its matches and findings.
        if (verifies) PdfRedactionPlan.CaptureResidualPages(readDocument, areaArray, nestedPathPrimitivesByPage, readPages, cancellationToken);
        else pageIdentities = PdfRedactionPlan.CaptureReviewedPages(readDocument, areaArray, clearedFields, nestedPathPrimitivesByPage,
            areaPagesOnly: purpose != PlanPurpose.Review, readsEveryText: purpose == PlanPurpose.Removal, readPages, out reviewedTextObjectScopes, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentReadResult logical = searched.Logical ?? ReadAreaPages(readDocument, areaArray, layoutOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentInfo info = preflight.UncheckedDocumentInfo ?? PdfInspector.Inspect(pdf, options);
        var matches = new List<PdfRedactionMatch>();
        var hiddenTextSpansByPage = new Dictionary<int, IReadOnlyList<PdfTextSpan>>();
        var hiddenImagePlacementsByPage = new Dictionary<int, IReadOnlyList<PdfImagePlacement>>();
        var inconclusiveOptionalContentPages = new HashSet<int>();
        var staleSelectionPages = new HashSet<int>();
        var generatedMarksByPage = new Dictionary<int, HashSet<int>>();

        foreach (PdfRedactionArea area in areaArray) {
            cancellationToken.ThrowIfCancellationRequested();
            if (area.GlyphSelection is PdfRedactionGlyphSelection selection && area.PageNumber <= readDocument.Pages.Count) {
                // A selection can name glyphs in hidden layers and artifacts, so resolve it against all of them.
                IReadOnlyList<PdfTextSpan> glyphSpans = searched.GetGlyphSpans(area.PageNumber, cancellationToken);
                bool resolved = AddSelectedGlyphMatches(area, selection, glyphSpans, matches, cancellationToken);
                // Verification plans run on the rewritten output, where selected glyphs are expected to be gone.
                if (!resolved && !verifies && staleSelectionPages.Add(area.PageNumber)) {
                    findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error, "redaction-search-selection-stale",
                        "This search mark no longer matches the document. Search again before applying it.",
                        pageNumber: area.PageNumber));
                }
            } else {
                AddTextMatches(area, logical, matches);
            }
            if (verifies && area.PageNumber <= readDocument.Pages.Count) {
                PdfReadPage residualPage = readDocument.Pages[area.PageNumber - 1];
                if (residualPage.HasUnsupportedOptionalContentViewUsageApplications()) {
                    if (inconclusiveOptionalContentPages.Add(area.PageNumber)) {
                        findings.Add(new PdfDiagnosticFinding(
                            OfficeDiagnosticSeverity.Error,
                            "redaction-plan-optional-content-inspection-inconclusive",
                            "Residual redaction inspection cannot determine optional-content visibility because the PDF uses unsupported View usage applications.",
                            pageNumber: area.PageNumber));
                    }
                } else if (!area.RequiresGlyphRewrite) {
                    if (!hiddenTextSpansByPage.TryGetValue(area.PageNumber, out IReadOnlyList<PdfTextSpan>? hiddenSpans)) {
                        hiddenSpans = residualPage.GetHiddenOptionalContentTextSpans(includeArtifactText: true);
                        hiddenTextSpansByPage.Add(area.PageNumber, hiddenSpans);
                    }
                    AddHiddenTextMatches(area, hiddenSpans, matches);
                }
            }
            if (area.IsHiddenOnly) {
                // A hidden-only selection paints nothing, so it has no claim on what shares its rectangle.
                AddAnnotationMatches(area, info.Pages, matches, readDocument);
                continue;
            }
            if (verifies && area.PageNumber <= readDocument.Pages.Count) {
                if (!hiddenImagePlacementsByPage.TryGetValue(area.PageNumber, out IReadOnlyList<PdfImagePlacement>? hiddenImagePlacements)) {
                    hiddenImagePlacements = readDocument.Pages[area.PageNumber - 1]
                        .GetImagePlacementsIncludingHiddenOptionalContent(area.PageNumber);
                    hiddenImagePlacementsByPage.Add(area.PageNumber, hiddenImagePlacements);
                }
                AddImagePlacementMatches(area, hiddenImagePlacements, matches, findings);
            } else {
                AddImageMatches(area, logical.Images, matches, findings);
            }
            AddAnnotationMatches(area, info.Pages, matches, readDocument);
            if (area.PageNumber <= readDocument.Pages.Count) {
                PdfReadPage page = readDocument.Pages[area.PageNumber - 1];
                IReadOnlyList<PdfPageVisualPrimitive> primitives = nestedPathPrimitivesByPage[area.PageNumber];
                if (!generatedMarksByPage.TryGetValue(area.PageNumber, out HashSet<int>? generatedMarks)) {
                    generatedMarks = verifies
                        ? FindGeneratedRedactionMarks(areaArray, area.PageNumber, page, primitives) : new HashSet<int>();
                    generatedMarksByPage.Add(area.PageNumber, generatedMarks);
                }
                AddPathMatches(area, page, primitives, matches, findings, generatedMarks);
            }
        }

        PdfRedactionFormAnalysis forms = PdfRedactionApplier.AnalyzeFormFields(readDocument, areaArray, readDocument.ReadOptions.Limits);
        foreach (PdfRedactionAffectedField field in forms.Fields) {
            int pageNumber = field.Pages.Count > 0 ? field.Pages.Min() : areaArray[0].PageNumber;
            double x = 0D, y = 0D, width = 0D, height = 0D;
            if (field.FirstWidget is PdfDictionary widget) PdfRedactionApplier.TryReadFieldRectangle(readDocument.Objects, widget, out x, out y, out width, out height);
            // The field name, never the value: the plan is shown to people deciding about that value.
            matches.Add(new PdfRedactionMatch(PdfRedactionMatchKind.FormField, areaArray.FirstOrDefault(area => area.PageNumber == pageNumber) ?? areaArray[0],
                pageNumber, x, y, width, height, field.Name, "Field", null));
        }
        if (forms.Fields.Any(static field => field.NameHoldsSearch)) findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error,
            "redaction-search-field-name-unsupported", "A form field name holds searched text and cannot be changed safely."));
        if (forms.XfaHoldsSearch) {
            matches.Add(new PdfRedactionMatch(PdfRedactionMatchKind.FormField, areaArray[0], areaArray[0].PageNumber, 0D, 0D, 0D, 0D, "XFA form data", "XFA", null));
            if (!forms.XfaCanBeRemoved && !verifies) {
                findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error, "redaction-search-form-xfa-unsupported",
                    "This form's content is defined by XFA data that holds the searched text, and removing that data would remove the form. It can't be redacted by search."));
            }
        }

        var searchedMetadata = PdfRedactionApplier.SearchMetadataHolders(readDocument.Objects, readDocument.CatalogDictionary, readDocument.TrailerRaw,
            readDocument.Pages.Select(static page => page.ObjectNumber).ToArray(), areaArray.Select(static area => area.SearchCriteria).OfType<PdfRedactionSearchCriteria>().Distinct().ToArray(), readDocument.ReadOptions.Limits, cancellationToken);
        var navigation = PdfRedactionNavigation.Search(readDocument.Objects, readDocument.CatalogDictionary,
            areaArray.Select(static area => area.SearchCriteria).OfType<PdfRedactionSearchCriteria>().Distinct().ToArray(), cancellationToken);
        foreach (PdfDictionary title in navigation.Titles) {
            PdfRedactionArea anchor = areaArray[0];
            matches.Add(new PdfRedactionMatch(PdfRedactionMatchKind.BookmarkTitle, anchor, anchor.PageNumber,
                0D, 0D, 0D, 0D, null, "BookmarkTitle", null));
        }
        if (navigation.Titles.Count > 0) findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Information,
            "redaction-search-outline-titles", "Matching bookmark titles will be cleared while their navigation links are retained."));
        if (navigation.DestinationMatch) findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error,
            "redaction-search-destination-unsupported", "A navigation destination identifier holds searched text and cannot be renamed safely."));
        if (purpose != PlanPurpose.TextRemoval && (preflight.Probe.HasBookmarks || preflight.Probe.HasOpenActions) && !PdfRedactionNavigation.CanPlanNavigation(readDocument, cancellationToken)) findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Error,
            "redaction-navigation-unsupported", "PDF navigation contains an unsupported action or destination and cannot be preserved safely."));
        if (searchedMetadata.Owners.Count > 0 || searchedMetadata.Info) findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Information,
            "redaction-search-metadata", "Metadata holding searched text will be removed, including matching catalog or page XMP and the Info dictionary."));

        var imageFingerprints = new Dictionary<int, IReadOnlyList<string>>();
        foreach (PdfRedactionMatch match in matches) {
            if (match.Kind != PdfRedactionMatchKind.ImagePlacement || match.ObjectNumber is not int imageObject) continue;
            if (!imageFingerprints.TryGetValue(imageObject, out IReadOnlyList<string>? fingerprints)) {
                fingerprints = readDocument.Objects.TryGetValue(imageObject, out PdfIndirectObject? indirect) && indirect.Value is PdfStream image
                    ? PdfRedactionApplier.FingerprintImageData(readDocument.Objects, image) : Array.Empty<string>();
                imageFingerprints.Add(imageObject, fingerprints);
            }
            match.ImageDataSha256 = fingerprints;
        }

        if (purpose == PlanPurpose.Review) AddTextCopyFinding(readDocument, areaArray, matches, findings, cancellationToken);
        findings.Add(new PdfDiagnosticFinding(
            OfficeDiagnosticSeverity.Information,
            "redaction-plan-only",
            "This plan reports intersections with the exact reviewed geometry. It does not remove or rewrite PDF content."));
        cancellationToken.ThrowIfCancellationRequested();

        if (verifies) {
            return new PdfRedactionPlan(preflight, areaArray, matches.AsReadOnly(), findings.AsReadOnly(), searchCriteria: null, PdfRedactionPlan.ComputeSourceSha256(pdf));
        }
        HashSet<string> alternateTextSections = PdfRedactionApplier.CaptureAlternateTextSections(readDocument, cancellationToken);
        return new PdfRedactionPlan(
            preflight,
            areaArray,
            matches.AsReadOnly(),
            findings.AsReadOnly(),
            searchCriteria: null,
            PdfRedactionPlan.ComputeSourceSha256(pdf),
            pageIdentities,
            reviewedTextObjectScopes,
            alternateTextSections: alternateTextSections,
            alternateTextPlacements: PdfRedactionApplier.CaptureAlternateTextPlacements(readDocument, alternateTextSections, cancellationToken)) { ClearedFields = clearedFields };
    }

    /// <summary>Reads the text blocks and images of the pages that hold an area. Areas never match content of another page.</summary>
    private static PdfDocumentReadResult ReadAreaPages(PdfReadDocument document, PdfRedactionArea[] areas, PdfTextLayoutOptions? layoutOptions, CancellationToken cancellationToken) {
        PdfPageRange[] pages = areas.Select(static area => area.PageNumber).Where(page => page >= 1 && page <= document.Pages.Count)
            .Distinct().OrderBy(static page => page).Select(static page => new PdfPageRange(page, page)).ToArray();
        return pages.Length == 0
            ? PdfDocumentReadResult.From(document, layoutOptions, cancellationToken)
            : PdfDocumentReadEngine.Read(document, new PdfLoadOptions {
                LayoutOptions = layoutOptions ?? new PdfTextLayoutOptions(),
                PageSelector = PdfPageSelection.FromRanges(pages).ToPageSelector()
            }, cancellationToken);
    }

    /// <summary>Plans redaction impact for a PDF file.</summary>
    public static PdfRedactionPlan Plan(string path, IEnumerable<PdfRedactionArea> areas, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        byte[] pdf = PdfDocumentSource.FromPath(path, options, cancellationToken).Bytes;
        return Plan(pdf, areas, layoutOptions, options, cancellationToken: cancellationToken);
    }

    /// <summary>Plans redaction impact for a readable PDF stream.</summary>
    public static PdfRedactionPlan Plan(Stream stream, IEnumerable<PdfRedactionArea> areas, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        byte[] pdf = PdfDocumentSource.FromRemainingStream(stream, options, cancellationToken).Bytes;
        return Plan(pdf, areas, layoutOptions, options, cancellationToken: cancellationToken);
    }

    private static void AddTextMatches(PdfRedactionArea area, PdfDocumentReadResult document, List<PdfRedactionMatch> matches) {
        foreach (PdfLogicalTextBlock block in document.TextBlocks) {
            if (block.PageNumber != area.PageNumber) {
                continue;
            }

            if (block.Spans.Count > 0 && !block.Spans.Any(span =>
                PdfTextSpanGeometry.IntersectsAreaAtCharacterLevel(span, area))) {
                continue;
            }

            PdfTextSpanBounds bounds = GetTextBlockBounds(block, document.Pages.First(page => page.PageNumber == block.PageNumber));
            if (!area.IntersectsRectangle(bounds.Left, bounds.Bottom, bounds.Width, bounds.Height)) {
                continue;
            }

            matches.Add(new PdfRedactionMatch(
                PdfRedactionMatchKind.TextBlock,
                area,
                block.PageNumber,
                bounds.Left,
                bounds.Bottom,
                bounds.Width,
                bounds.Height,
                block.Text,
                null,
                null));
        }
    }

    // Reports what the mark removes, not everything its rectangle touches. Returns false when a selected glyph is missing.
    private static bool AddSelectedGlyphMatches(PdfRedactionArea area, PdfRedactionGlyphSelection selection, IReadOnlyList<PdfTextSpan> spans,
        List<PdfRedactionMatch> matches, CancellationToken cancellationToken) {
        var resolved = new HashSet<int>();
        var blockText = new System.Text.StringBuilder();
        PdfTextSpanBounds? blockBounds = null;
        foreach (PdfTextSpan span in spans) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!area.TargetsSpan(PdfTextSpanGeometry.GetRedactionBounds(span)) || !span.TryGetGlyphs(out IReadOnlyList<PdfTextGlyph> glyphs)) continue;
            PdfTextGlyph[] selected = glyphs.Where(glyph => selection.Contains(glyph.X, glyph.Y, glyph.EncodedBytes)).ToArray();
            if (selected.Length == 0) continue;
            PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] boundaries);
            double left = double.PositiveInfinity, bottom = double.PositiveInfinity;
            double right = double.NegativeInfinity, top = double.NegativeInfinity;
            foreach (PdfTextGlyph glyph in selected) {
                selection.MarkResolved(glyph.X, glyph.Y, glyph.EncodedBytes, resolved);
                PdfTextSpanBounds bounds = PdfTextSpanGeometry.GetRedactionGlyphBounds(span, boundaries[glyph.TextStart], glyph.PaintedAdvance);
                left = Math.Min(left, bounds.Left); bottom = Math.Min(bottom, bounds.Bottom);
                right = Math.Max(right, bounds.Right); top = Math.Max(top, bounds.Top);
            }
            string text = string.Concat(selected.Select(static glyph => glyph.Text));
            if (selection.IsCompleteBlock) {
                blockText.Append(text);
                blockBounds = blockBounds is PdfTextSpanBounds current
                    ? new PdfTextSpanBounds(Math.Min(current.Left, left), Math.Min(current.Bottom, bottom), Math.Max(current.Right, right), Math.Max(current.Top, top))
                    : new PdfTextSpanBounds(left, bottom, right, top);
                continue;
            }
            matches.Add(new PdfRedactionMatch(PdfRedactionMatchKind.TextBlock, area, area.PageNumber, left, bottom, right - left, top - bottom, text, null, null));
        }
        // A block is one reviewed item, whatever text runs it was written in.
        if (blockBounds is PdfTextSpanBounds block) {
            matches.Add(new PdfRedactionMatch(PdfRedactionMatchKind.TextBlock, area, area.PageNumber, block.Left, block.Bottom,
                block.Right - block.Left, block.Top - block.Bottom, blockText.ToString(), null, null));
        }
        return resolved.Count == selection.Count;
    }

    private static double GetEffectiveFontSize(PdfLogicalTextBlock block) {
        return block.FontSize > 0D && !double.IsNaN(block.FontSize) && !double.IsInfinity(block.FontSize)
            ? block.FontSize
            : DefaultTextHeight;
    }

    private static PdfTextSpanBounds GetTextBlockBounds(PdfLogicalTextBlock block, PdfLogicalPage page) {
        if (block.Spans.Count > 0) {
            double left = double.MaxValue;
            double bottom = double.MaxValue;
            double right = double.MinValue;
            double top = double.MinValue;
            for (int index = 0; index < block.Spans.Count; index++) {
                PdfTextSpanBounds spanBounds = PdfTextSpanGeometry.GetRedactionBounds(block.Spans[index]);
                left = Math.Min(left, spanBounds.Left);
                bottom = Math.Min(bottom, spanBounds.Bottom);
                right = Math.Max(right, spanBounds.Right);
                top = Math.Max(top, spanBounds.Top);
            }

            return new PdfTextSpanBounds(left, bottom, right, top);
        }

        if (block.VisualBounds is PdfLogicalVisualBounds visualBounds) {
            PdfVisualBounds userBounds = page.TransformVisualBoundsToUser(
                visualBounds.Left,
                visualBounds.Top,
                visualBounds.Right,
                visualBounds.Bottom);
            return new PdfTextSpanBounds(userBounds.Left, userBounds.Top, userBounds.Right, userBounds.Bottom);
        }

        double fontSize = GetEffectiveFontSize(block);
        double x = Math.Min(block.XStart, block.XEnd);
        double width = Math.Max(1D, Math.Abs(block.XEnd - block.XStart));
        return new PdfTextSpanBounds(x, block.BaselineY - fontSize * 0.25D, x + width, block.BaselineY + fontSize);
    }

    private static void AddAnnotationMatches(PdfRedactionArea area, IReadOnlyList<PdfPageInfo> pages, List<PdfRedactionMatch> matches, PdfReadDocument document) {
        foreach (PdfPageInfo page in pages) {
            if (page.PageNumber != area.PageNumber) {
                continue;
            }

            foreach (PdfAnnotation annotation in page.Annotations) {
                if (!area.IntersectsUnderlay(annotation.X1, annotation.Y1, annotation.Width, annotation.Height) &&
                    !PdfRedactionApplier.CarriesSearchedText(document.Objects, document.Pages[page.PageNumber - 1].ObjectNumber, annotation, new[] { area }, document.ReadOptions.Limits)) {
                    continue;
                }

                matches.Add(new PdfRedactionMatch(
                    PdfRedactionMatchKind.Annotation,
                    area,
                    page.PageNumber,
                    annotation.X1,
                    annotation.Y1,
                    annotation.Width,
                    annotation.Height,
                    annotation.Contents,
                    annotation.Subtype,
                    annotation.ObjectNumber));
            }
        }
    }

    private static void AddImageMatches(PdfRedactionArea area, IReadOnlyList<PdfLogicalImage> images, List<PdfRedactionMatch> matches, List<PdfDiagnosticFinding> findings) {
        foreach (PdfLogicalImage image in images) {
            if (image.PageNumber != area.PageNumber) {
                continue;
            }

            foreach (PdfImagePlacement placement in image.Placements) {
                AddImagePlacementMatch(area, placement, matches, findings);
            }
        }
    }

    private static void AddImagePlacementMatches(
        PdfRedactionArea area,
        IReadOnlyList<PdfImagePlacement> placements,
        List<PdfRedactionMatch> matches,
        List<PdfDiagnosticFinding> findings) {
        for (int i = 0; i < placements.Count; i++) {
            PdfImagePlacement placement = placements[i];
            if (placement.PageNumber == area.PageNumber) AddImagePlacementMatch(area, placement, matches, findings);
        }
    }

    private static void AddImagePlacementMatch(
        PdfRedactionArea area,
        PdfImagePlacement placement,
        List<PdfRedactionMatch> matches,
        List<PdfDiagnosticFinding> findings) {
        if (!area.IntersectsRectangle(placement.X, placement.Y, placement.Width, placement.Height)) return;

        matches.Add(new PdfRedactionMatch(
            PdfRedactionMatchKind.ImagePlacement,
            area,
            placement.PageNumber,
            placement.X,
            placement.Y,
            placement.Width,
            placement.Height,
            null,
            null,
            placement.ObjectNumber == 0 ? null : placement.ObjectNumber,
            placement.ResourceName,
            placement));

        findings.Add(new PdfDiagnosticFinding(
            area.ContentScope == PdfRedactionContentScope.TextOnly ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
            "redaction-plan-image-intersection",
            area.ContentScope == PdfRedactionContentScope.TextOnly
                ? "Redaction area intersects an image placement retained by the TextOnly policy."
                : "Redaction area intersects an image placement. Applying the plan rewrites supported image pixels and otherwise follows the configured fail-closed, whole-placement removal, or explicit visual-overlay policy.",
            placement.ObjectNumber == 0 ? null : placement.ObjectNumber,
            placement.PageNumber));
    }

    private static void AddHiddenTextMatches(
        PdfRedactionArea area,
        IReadOnlyList<PdfTextSpan> spans,
        List<PdfRedactionMatch> matches) {
        for (int i = 0; i < spans.Count; i++) {
            PdfTextSpan span = spans[i];
            PdfTextSpanBounds bounds = PdfTextSpanGeometry.GetRedactionBounds(span);
            if (!area.IntersectsRectangle(bounds.Left, bounds.Bottom, bounds.Width, bounds.Height)) continue;
            matches.Add(new PdfRedactionMatch(
                PdfRedactionMatchKind.TextBlock,
                area,
                area.PageNumber,
                bounds.Left,
                bounds.Bottom,
                bounds.Width,
                bounds.Height,
                span.Text,
                null,
                null));
        }
    }

    private static void AddPathMatches(
        PdfRedactionArea area,
        PdfReadPage page,
        IReadOnlyList<PdfPageVisualPrimitive> primitives,
        List<PdfRedactionMatch> matches,
        List<PdfDiagnosticFinding> findings,
        HashSet<int> generatedMarks) {
        for (int i = 0; i < primitives.Count; i++) {
            PdfPageVisualPrimitive primitive = primitives[i];
            if (generatedMarks.Contains(i)) continue;
            double strokePadding = primitive.HasStrokePaint ? Math.Max(0D, primitive.StrokeWidth) / 2D : 0D;
            double left = primitive.X - strokePadding;
            double top = primitive.Y - strokePadding;
            double right = primitive.X + primitive.Width + strokePadding;
            double bottom = primitive.Y + primitive.Height + strokePadding;
            PdfVisualBounds userBounds = page.TransformVisualBoundsToUser(left, top, right, bottom);
            if (!area.IntersectsUnderlay(userBounds.Left, userBounds.Top, userBounds.Width, userBounds.Height)) continue;
            matches.Add(new PdfRedactionMatch(
                PdfRedactionMatchKind.VectorPath,
                area,
                area.PageNumber,
                userBounds.Left,
                userBounds.Top,
                userBounds.Width,
                userBounds.Height,
                null,
                primitive.Kind.ToString(),
                null));
            findings.Add(new PdfDiagnosticFinding(
                area.ContentScope == PdfRedactionContentScope.TextOnly ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
                primitive.ContentOrderKey?.Depth > 1
                    ? "redaction-plan-nested-vector-intersection"
                    : "redaction-plan-vector-intersection",
                area.ContentScope == PdfRedactionContentScope.TextOnly
                    ? "The redaction area intersects vector content retained by the TextOnly policy."
                    : primitive.ContentOrderKey?.Depth > 1
                    ? "The redaction area intersects vector content inside a nested Form XObject. Applying the plan removes it from this placement of the form when path removal is enabled; otherwise applied-plan verification remains unverified while the path survives."
                    : "The redaction area intersects a page-level vector path. Applying the plan removes supported intersecting paths when path removal is enabled; otherwise applied-plan verification remains unverified while the path survives.",
                pageNumber: area.PageNumber));
        }
    }

    // Marks on adjacent lines overlap, so one area's mark must not read as residual content in the next.
    private static HashSet<int> FindGeneratedRedactionMarks(
        IReadOnlyList<PdfRedactionArea> areas,
        int pageNumber,
        PdfReadPage page,
        IReadOnlyList<PdfPageVisualPrimitive> primitives) {
        var marks = new HashSet<int>();
        foreach (PdfRedactionArea area in areas) {
            if (area.PageNumber != pageNumber) continue;
            int mark = FindGeneratedRedactionMarkIndex(area, areas, page, primitives);
            if (mark >= 0) marks.Add(mark);
        }
        return marks;
    }

    private static int FindGeneratedRedactionMarkIndex(
        PdfRedactionArea area,
        IReadOnlyList<PdfRedactionArea> areas,
        PdfReadPage page,
        IReadOnlyList<PdfPageVisualPrimitive> primitives) {
        PdfVisualBounds visualArea = page.TransformBoundsToVisual(area.X, area.Y, area.Right, area.Top);
        for (int i = primitives.Count - 1; i >= 0; i--) {
            PdfPageVisualPrimitive primitive = primitives[i];
            if (primitive.ContentOrderKey?.Depth > 1) {
                continue;
            }
            bool rectangleMark = primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle && primitive.HasFillPaint && !primitive.HasStrokePaint;
            bool exactMark = area.ExactGeometry is not null && (primitive.HasFillPaint || primitive.HasStrokePaint);
            // Freehand review bounds include the round-cap stroke radius;
            // primitive bounds describe the centerline before that padding.
            double strokePadding = area.ExactGeometry?.Kind == PdfRedactionRegionKind.Freehand && primitive.HasStrokePaint
                ? Math.Max(0D, primitive.StrokeWidth) / 2D : 0D;
            if (rectangleMark && IsWiderPrivacyMark(area, areas, page, visualArea, primitive)) return i;
            if ((rectangleMark || exactMark) && AreClose(primitive.X - strokePadding, visualArea.Left) &&
                AreClose(primitive.Y - strokePadding, visualArea.Top) &&
                AreClose(primitive.Width + strokePadding * 2D, visualArea.Width) &&
                AreClose(primitive.Height + strokePadding * 2D, visualArea.Height)) {
                return i;
            }
        }
        return -1;
    }

    /// <summary>
    /// Whether a rectangle has the bounds a mark wider than its area is painted with. The width quantum and merge distance
    /// aren't known here, but the edges they can produce are.
    /// </summary>
    private static bool IsWiderPrivacyMark(PdfRedactionArea area, IReadOnlyList<PdfRedactionArea> areas, PdfReadPage page, PdfVisualBounds visualArea, PdfPageVisualPrimitive primitive) {
        double left = primitive.X, top = primitive.Y, right = primitive.X + primitive.Width, bottom = primitive.Y + primitive.Height;
        if (area.AppearanceMode == PdfRedactionAppearanceMode.Exact ||
            left > visualArea.Left + 0.0001D || top > visualArea.Top + 0.0001D || right < visualArea.Right - 0.0001D || bottom < visualArea.Bottom - 0.0001D) return false;
        if (area.AppearanceMode == PdfRedactionAppearanceMode.MergeNearby) {
            // A merged mark takes each of its edges from one of the areas it joins.
            PdfVisualBounds[] merged = areas.Where(candidate => candidate.PageNumber == area.PageNumber && candidate.AppearanceMode == area.AppearanceMode)
                .Select(candidate => page.TransformBoundsToVisual(candidate.X, candidate.Y, candidate.Right, candidate.Top)).ToArray();
            return merged.Any(bounds => AreClose(bounds.Left, left)) && merged.Any(bounds => AreClose(bounds.Right, right)) &&
                merged.Any(bounds => AreClose(bounds.Top, top)) && merged.Any(bounds => AreClose(bounds.Bottom, bottom));
        }
        if (page.GetGeometry().EffectiveBox is not PdfPageBox box) return false;
        PdfVisualBounds line = page.TransformBoundsToVisual(box.Left, area.Y, box.Right, area.Top);
        if (page.RotationDegrees % 180 != 0) {
            (left, right, top, bottom) = (top, bottom, left, right);
            visualArea = new PdfVisualBounds(visualArea.Top, visualArea.Left, visualArea.Bottom, visualArea.Right);
            line = new PdfVisualBounds(line.Top, line.Left, line.Bottom, line.Right);
        }
        if (!AreClose(top, visualArea.Top) || !AreClose(bottom, visualArea.Bottom)) return false;
        bool startsAtEdge = AreClose(left, line.Left), endsAtEdge = AreClose(right, line.Right);
        if (area.AppearanceMode == PdfRedactionAppearanceMode.FullLine) return startsAtEdge && endsAtEdge;
        // The added width is split evenly unless the page ends first.
        return startsAtEdge || endsAtEdge || AreClose(visualArea.Left - left, right - visualArea.Right);
    }

    private static bool AreClose(double left, double right) => Math.Abs(left - right) < 0.0001D;

    private static bool Intersects(double ax, double ay, double aw, double ah, double bx, double by, double bw, double bh) {
        return ax < bx + bw &&
            ax + aw > bx &&
            ay < by + bh &&
            ay + ah > by;
    }
}
