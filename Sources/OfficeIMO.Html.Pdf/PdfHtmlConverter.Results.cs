using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

public static partial class PdfHtmlConverterExtensions {
    /// <summary>Renders an opened PDF as HTML and returns a machine-readable export summary.</summary>
    internal static PdfHtmlConversionResult ToHtmlResult(this PdfCore.PdfDocument document, PdfHtmlExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(document);
        return ReadForHtml(document, options, cancellationToken)
            .ToHtmlResult(CreateRenderOptionsAfterPreselection(options, document), cancellationToken);
    }

    /// <summary>
    /// Renders an already loaded logical PDF model as HTML and returns a machine-readable export summary.
    /// </summary>
    internal static PdfHtmlConversionResult ToHtmlResult(this PdfCore.PdfDocumentReadResult document, PdfHtmlExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(document);

        options = (options ?? new PdfHtmlExportOptions()).CloneForConversion();
        options.CancellationToken = cancellationToken;
        options.CancellationToken.ThrowIfCancellationRequested();
        options.Validate();
        IReadOnlyList<PdfCore.PdfLogicalPage> pages = GetRenderPages(document, options);
        options.ScaleDefaultOutputLimit(pages.Count);
        PdfCore.PdfLogicalContentProjection.RequireComplete(document, cancellationToken);
        string html;
        try {
            html = options.Profile switch {
                PdfHtmlProfile.Semantic => RenderSemanticDocument(document, pages, options),
                PdfHtmlProfile.PositionedReview => RenderPositionedReviewDocument(document, pages, options),
                _ => throw new ArgumentOutOfRangeException(nameof(options.Profile), options.Profile, "Unsupported PDF HTML profile.")
            };
        } catch (Exception exception) when (
            options.MaxOutputCharacters.HasValue &&
            IsOutputBuilderCapacityException(exception)) {
            throw OutputLimit(options, "it was being rendered", exception);
        }
        ReportProfileFidelity(document, pages, options);
        return new PdfHtmlConversionResult(html, BuildExportSummary(document, pages, options, document.SourcePageCount), options.Report);
    }

    private static void ReportProfileFidelity(
        PdfCore.PdfDocumentReadResult document,
        IReadOnlyList<PdfCore.PdfLogicalPage> pages,
        PdfHtmlExportOptions options) {
        ReportMetadataFidelity(document.Properties, document.SourceFidelityFacts.HasXmpMetadata, options);
        int textBlockCount = 0;
        int tableCount = 0;
        int imageCount = 0;
        int linkCount = 0;
        int skippedLinkCount = 0;
        int formWidgetCount = 0;
        int unrepresentedVectorCount = 0;
        int annotationCount = 0;
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfLogicalPage page = pages[pageIndex];
            textBlockCount += page.TextBlocks.Count;
            tableCount += page.Tables.Count;
            imageCount += page.Images.Count(image =>
                PdfCore.PdfImagePlacementImportPolicy.HasVisiblePlacement(page, image));
            linkCount += page.Links.Count;
            formWidgetCount += page.FormWidgets.Count;
            unrepresentedVectorCount += page.UnrepresentedVectorPrimitiveCount;
            annotationCount += page.Annotations.Count(static annotation =>
                !string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(annotation.Subtype, "Widget", StringComparison.OrdinalIgnoreCase));
            if (options.IncludeLinkAnnotations) {
                skippedLinkCount += page.Links.Count(static link => !HasHtmlLinkTarget(link));
            }
        }

        if (options.Profile == PdfHtmlProfile.Semantic &&
            textBlockCount + tableCount + imageCount + unrepresentedVectorCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfSemanticLayoutReflowed,
                "Semantic HTML reconstructs readable document structure; fixed PDF coordinates, pagination, and authoring layout are not preserved.",
                OfficeDiagnosticSeverity.Information,
                OfficeConversionLossKind.Approximation);
        }

        if (PdfCore.PdfLogicalPage.DescribeSkippedTableBorders(pages) is { } skippedBorders) {
            AddWarning(
                options,
                PdfCore.PdfLogicalPage.SkippedTableBordersCode,
                skippedBorders,
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Approximation);
        }

        if (PdfCore.PdfLogicalPage.DescribeSkippedBodyText(pages) is { } skippedBodyText) {
            AddWarning(
                options,
                PdfCore.PdfLogicalPage.SkippedBodyTextCode,
                skippedBodyText,
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        if (options.Profile == PdfHtmlProfile.Semantic && unrepresentedVectorCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfVectorAppearanceOmitted,
                unrepresentedVectorCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " vector primitives were not represented by HTML content or detected table structure.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        if (options.ImageExportMode == OfficeImageExportMode.None && imageCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfImagesOmitted,
                imageCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " PDF images were omitted because image output is disabled.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        } else if (options.ImageExportMode == OfficeImageExportMode.Placeholder &&
                   imageCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfImagePixelsOmitted,
                imageCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " PDF images were represented by readable placeholders without their source pixels.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        skippedLinkCount += options.IncludeLinkAnnotations ? 0 : linkCount;
        if (skippedLinkCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfLinkAnnotationsOmitted,
                skippedLinkCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " PDF link annotations were omitted because link output is disabled or the target is unsupported.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        if (formWidgetCount > 0) {
            if (options.IncludeFormWidgets) {
                AddWarning(
                    options,
                    OfficeDiagnosticCodes.PdfFormWidgetsFlattened,
                    formWidgetCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                    " PDF form widgets were represented as static text; field editing and interactive behavior were not preserved.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Approximation);
            } else {
                AddWarning(
                    options,
                    OfficeDiagnosticCodes.PdfFormWidgetsOmitted,
                    formWidgetCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                    " PDF form widgets were omitted because form output is disabled.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission);
            }
        }

        int unplacedFormFieldCount = document.SourceFidelityFacts.UnplacedFormFieldCount;
        if (unplacedFormFieldCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfFormDefinitionsOmitted,
                unplacedFormFieldCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " unplaced PDF form definitions were not represented in HTML.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        if (annotationCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfAnnotationsOmitted,
                annotationCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " non-link PDF annotations are not represented by the HTML profiles.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        int optionalContentPageCount = pages.Count(static page => page.HasOptionalContentUsage);
        if (optionalContentPageCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfOptionalContentGroupsFlattened,
                optionalContentPageCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " selected PDF pages use optional content that was flattened to the current visible projection; layer controls and alternate visibility states were not preserved.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Approximation);
        }

        int outlineCount = CountOutlines(document.Catalog.Bookmarks);
        int preservedOutlineCount = options.IncludeOutlines
            ? CountPreservedOutlines(document, pages)
            : 0;
        int omittedOutlineCount = Math.Max(0, outlineCount - preservedOutlineCount);
        if (omittedOutlineCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfOutlinesOmitted,
                omittedOutlineCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " PDF outline entries or navigation targets were omitted because outline output is disabled or their destination is outside the selected pages.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        if (document.SourceFidelityFacts.AttachmentCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfAttachmentsOmitted,
                document.SourceFidelityFacts.AttachmentCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " PDF embedded files were not represented in HTML output.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        if (document.Catalog.HasSecurityState) {
            AddWarning(options, OfficeDiagnosticCodes.PdfSourceSecurityNotReconstructed,
                "PDF encryption, signature, permission, or revision state was not carried into HTML output.",
                OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission);
        }
        if (document.Catalog.PageLabels.Count > 0 &&
            document.Catalog.PageLabels.Any(label => pages.Any(page => page.PageNumber >= label.StartPageNumber))) {
            AddWarning(options, OfficeDiagnosticCodes.PdfPageLabelsNotReconstructed,
                "PDF page-label rules were not carried into HTML output.",
                OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission);
        }

        if (document.SourceFidelityFacts.HasTaggedContent) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfTaggedStructureOmitted,
                "The source PDF's tagged accessibility structure tree was not recreated in HTML output.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }

        ActionDiagnosticSummary actionSummary = BuildActionDiagnosticSummary(document, pages);
        var selectedPageNumbers = new HashSet<int>(pages.Select(static page => page.PageNumber));
        int omittedDocumentActionCount = document.SourceFidelityFacts.CatalogActionCount -
            (document.SourceFidelityFacts.HasOpenAction && document.SourceFidelityFacts.CatalogContainsOpenAction ? 1 : 0) +
            actionSummary.SelectedPageActionCount +
            CountOmittedAnnotationActions(pages, selectedPageNumbers, options) +
            (document.SourceFidelityFacts.HasOpenAction ? 1 : 0);
        if (omittedDocumentActionCount > 0) {
            AddWarning(
                options,
                OfficeDiagnosticCodes.PdfDocumentActionsOmitted,
                omittedDocumentActionCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " PDF open, catalog, selected-page, or annotation actions were stripped from HTML output.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission);
        }
    }

    private static void ReportMetadataFidelity(
        PdfCore.PdfDocumentProperties metadata,
        bool hasXmpMetadata,
        PdfHtmlExportOptions options) {
        // The semantic body section retains all four fields even without a document shell.
        bool hasMetadataSection = options.Profile == PdfHtmlProfile.Semantic && options.IncludeMetadata;
        bool hasMetadataHead = options.DocumentOutput.Shell == OfficeHtmlShell.Document && options.IncludeMetadata;
        int omittedCount = 0;
        if (!hasMetadataSection && options.DocumentOutput.Shell == OfficeHtmlShell.Fragment && !string.IsNullOrWhiteSpace(metadata.Title)) omittedCount++;
        if (!hasMetadataSection && !hasMetadataHead) {
            if (!string.IsNullOrWhiteSpace(metadata.Author)) omittedCount++;
            if (!string.IsNullOrWhiteSpace(metadata.Subject)) omittedCount++;
            if (!string.IsNullOrWhiteSpace(metadata.Keywords)) omittedCount++;
        }
        if (metadata.Created.HasValue) omittedCount++;
        if (metadata.Modified.HasValue) omittedCount++;
        if (metadata.TrappingStatus.HasValue) omittedCount++;
        if (!string.IsNullOrWhiteSpace(metadata.PdfXVersion)) omittedCount++;
        if (!string.IsNullOrWhiteSpace(metadata.PdfXConformance)) omittedCount++;
        if (hasXmpMetadata) omittedCount++;
        if (omittedCount == 0) return;
        AddWarning(options, OfficeDiagnosticCodes.PdfMetadataOmitted,
            omittedCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            " PDF metadata fields or XMP packets were omitted from HTML output.",
            OfficeDiagnosticSeverity.Warning,
            OfficeConversionLossKind.Omission);
    }

    private static bool IsOutputBuilderCapacityException(Exception exception) =>
        exception is PdfHtmlOutputCapacityException ||
        exception is ArgumentOutOfRangeException argumentException &&
        (string.Equals(argumentException.ParamName, "valueCount", StringComparison.Ordinal) ||
         string.Equals(argumentException.ParamName, "requiredLength", StringComparison.Ordinal) ||
         string.Equals(argumentException.ParamName, "repeatCount", StringComparison.Ordinal)) &&
        argumentException.StackTrace?.IndexOf("System.Text.StringBuilder", StringComparison.Ordinal) >= 0;

    private static PdfHtmlExportSummary BuildExportSummary(PdfCore.PdfDocumentReadResult document, IReadOnlyList<PdfCore.PdfLogicalPage> pages, PdfHtmlExportOptions options, int sourcePageCount) {
        int textBlockCount = 0;
        int headingCount = 0;
        int listItemCount = 0;
        int tableCount = 0;
        int imageCount = 0;
        int imagePlacementCount = 0;
        int imagePlaceholderCount = options.EmittedImagePlaceholderCount;
        int linkCount = 0;
        int renderedLinkCount = 0;
        int renderedSafeUriLinkCount = 0;
        int renderedUnsafeUriLinkCount = 0;
        int renderedInternalDestinationLinkCount = 0;
        int formWidgetCount = 0;
        var pageNumbers = new int[pages.Count];
        var formFields = new HashSet<PdfCore.PdfFormField>();
        ActionDiagnosticSummary actionSummary = BuildActionDiagnosticSummary(document, pages);

        for (int i = 0; i < pages.Count; i++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfLogicalPage page = pages[i];
            pageNumbers[i] = page.PageNumber;
            textBlockCount += page.TextBlocks.Count;
            headingCount += page.Headings.Count;
            listItemCount += page.ListItems.Count;
            tableCount += page.Tables.Count;
            imageCount += page.Images.Count;
            linkCount += page.Links.Count;
            if (options.IncludeLinkAnnotations) {
                CountRenderedLinks(
                    page,
                    ref renderedLinkCount,
                    ref renderedSafeUriLinkCount,
                    ref renderedUnsafeUriLinkCount,
                    ref renderedInternalDestinationLinkCount);
            }

            formWidgetCount += page.FormWidgets.Count;
            for (int widgetIndex = 0; widgetIndex < page.FormWidgets.Count; widgetIndex++) {
                formFields.Add(page.FormWidgets[widgetIndex].Field);
            }

            for (int imageIndex = 0; imageIndex < page.Images.Count; imageIndex++) {
                PdfCore.PdfLogicalImage image = page.Images[imageIndex];
                imagePlacementCount += image.PlacementCount;
            }
        }

        formFields.UnionWith(document.Catalog.FormFields.Where(static field => field.HasUnplacedContent));
        int skippedLinkCount = Math.Max(0, linkCount - renderedLinkCount);
        int outlineCount = CountOutlines(document.Catalog.Bookmarks);
        int renderedOutlineCount = options.IncludeOutlines
            ? CountRenderedOutlines(document, pages)
            : 0;
        PdfHtmlProfileContract contract = PdfHtmlProfileContracts.Get(options.Profile);
        return new PdfHtmlExportSummary(
            options.Profile,
            contract.Id,
            pageNumbers,
            sourcePageCount,
            pages.Count,
            textBlockCount,
            headingCount,
            listItemCount,
            tableCount,
            imageCount,
            imagePlacementCount,
            imagePlaceholderCount,
            linkCount,
            renderedLinkCount,
            renderedSafeUriLinkCount,
            renderedUnsafeUriLinkCount,
            renderedInternalDestinationLinkCount,
            skippedLinkCount,
            outlineCount,
            renderedOutlineCount,
            formFields.Count,
            formWidgetCount,
            document.Catalog.HasAcroFormXfa,
            document.Catalog.AcroFormXfa?.PacketCount ?? 0,
            document.Catalog.AcroFormXfa?.StreamCount ?? 0,
            document.Catalog.AcroFormXfa?.TotalPayloadBytes ?? 0,
            actionSummary.HasOpenAction,
            actionSummary.CatalogActionCount > 0,
            actionSummary.SelectedPageActionCount > 0,
            actionSummary.SelectedAnnotationActionCount > 0,
            actionSummary.CatalogActionCount > 0 || actionSummary.SelectedPageActionCount > 0 || actionSummary.SelectedAnnotationActionCount > 0,
            actionSummary.PotentiallyUnsafeActionCount,
            actionSummary.JavaScriptActionCount,
            actionSummary.LaunchActionCount,
            actionSummary.SubmitFormActionCount,
            actionSummary.ImportDataActionCount,
            actionSummary.CatalogActionCount,
            actionSummary.PageActionCount,
            actionSummary.SelectedPageActionCount,
            actionSummary.AnnotationActionCount,
            actionSummary.SelectedAnnotationActionCount,
            options.Report.Warnings.Count,
            options.DocumentOutput.Shell == OfficeHtmlShell.Document,
            options.DocumentOutput.Shell == OfficeHtmlShell.Document && options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None,
            options.Style,
            options.ImageExportMode,
            contract.FidelityContract,
            contract.UnsupportedScope);
    }

    private static void CountRenderedLinks(
        PdfCore.PdfLogicalPage page,
        ref int renderedLinkCount,
        ref int renderedSafeUriLinkCount,
        ref int renderedUnsafeUriLinkCount,
        ref int renderedInternalDestinationLinkCount) {
        for (int linkIndex = 0; linkIndex < page.Links.Count; linkIndex++) {
            PdfCore.PdfLogicalLinkAnnotation link = page.Links[linkIndex];
            if (!HasHtmlLinkTarget(link)) {
                continue;
            }

            renderedLinkCount++;
            if (link.Uri is not null) {
                if (IsSafeLinkUri(link.Uri)) {
                    renderedSafeUriLinkCount++;
                } else {
                    renderedUnsafeUriLinkCount++;
                }
            } else {
                renderedInternalDestinationLinkCount++;
            }
        }
    }

    private static ActionDiagnosticSummary BuildActionDiagnosticSummary(PdfCore.PdfDocumentReadResult document, IReadOnlyList<PdfCore.PdfLogicalPage> pages) {
        int catalogActionCount = document.Catalog.CatalogActionCount;
        int selectedPageActionCount = 0;
        int selectedAnnotationActionCount = 0;
        int pageActionCount = document.PageActionCount;
        int annotationActionCount = CountAnnotationActions(document.Pages);
        var summary = new ActionDiagnosticSummary {
            HasOpenAction = HasScopedOpenAction(document.Catalog.OpenAction, pages),
            CatalogActionCount = catalogActionCount,
            PageActionCount = pageActionCount,
            AnnotationActionCount = annotationActionCount
        };

        if (catalogActionCount > 0) {
            for (int i = 0; i < document.Catalog.CatalogActions.Count; i++) {
                summary.Add(document.Catalog.CatalogActions[i].ActionType);
            }
        }

        for (int i = 0; i < pages.Count; i++) {
            PdfCore.PdfLogicalPage page = pages[i];
            selectedPageActionCount += page.PageActionCount;
            for (int actionIndex = 0; actionIndex < page.PageActions.Count; actionIndex++) {
                summary.Add(page.PageActions[actionIndex].ActionType);
            }

            for (int annotationIndex = 0; annotationIndex < page.Annotations.Count; annotationIndex++) {
                AddAnnotationActions(page.Annotations[annotationIndex], ref selectedAnnotationActionCount, ref summary);
            }
        }

        summary.SelectedPageActionCount = selectedPageActionCount;
        summary.SelectedAnnotationActionCount = selectedAnnotationActionCount;
        return summary;
    }

    private static void AddAnnotationActions(PdfCore.PdfAnnotation annotation, ref int selectedAnnotationActionCount, ref ActionDiagnosticSummary summary) {
        if (annotation.HasAction) {
            selectedAnnotationActionCount++;
            summary.Add(annotation.ActionType);
        }

        for (int i = 0; i < annotation.AdditionalActions.Count; i++) {
            selectedAnnotationActionCount++;
            summary.Add(annotation.AdditionalActions[i].ActionType);
        }

        for (int i = 0; i < annotation.ChainedActions.Count; i++) {
            selectedAnnotationActionCount++;
            summary.Add(annotation.ChainedActions[i].ActionType);
        }
    }

    private static int CountOmittedAnnotationActions(
        IReadOnlyList<PdfCore.PdfLogicalPage> pages,
        ISet<int> selectedPageNumbers,
        PdfHtmlExportOptions options) {
        int omittedCount = 0;
        long comparisonWork = 0;
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfCore.PdfLogicalPage page = pages[pageIndex];
            var representedLinks = new HashSet<int>();
            int nextLinkIndex = 0;
            for (int annotationIndex = 0; annotationIndex < page.Annotations.Count; annotationIndex++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                PdfCore.PdfAnnotation annotation = page.Annotations[annotationIndex];
                omittedCount += annotation.AdditionalActions.Count;
                omittedCount += annotation.ChainedActions.Count;
                if (!annotation.HasAction &&
                    !string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase)) continue;
                if (annotation.HasAction && !options.IncludeLinkAnnotations) {
                    omittedCount++;
                    continue;
                }
                bool represented = TryMatchRepresentedPrimaryLinkAction(
                    page, annotation, selectedPageNumbers, representedLinks, options,
                    ref nextLinkIndex, ref comparisonWork, out bool hasDirectLinkDestination);
                if (!annotation.HasAction && !hasDirectLinkDestination) {
                    continue;
                }

                if (!represented) {
                    omittedCount++;
                }
            }
        }

        return omittedCount;
    }

    private static bool TryMatchRepresentedPrimaryLinkAction(
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfAnnotation annotation,
        ISet<int> selectedPageNumbers,
        HashSet<int> representedLinks,
        PdfHtmlExportOptions options,
        ref int nextLinkIndex,
        ref long comparisonWork,
        out bool hasDirectLinkDestination) {
        hasDirectLinkDestination = false;
        if (!string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        for (int pass = 0; pass < 2; pass++) {
            int first = pass == 0 ? nextLinkIndex : 0;
            int last = pass == 0 ? page.Links.Count : nextLinkIndex;
            for (int linkIndex = first; linkIndex < last; linkIndex++) {
                if ((comparisonWork & 255L) == 0L) options.CancellationToken.ThrowIfCancellationRequested();
                comparisonWork++;
                if (comparisonWork > options.MaxAnnotationMatchWork)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxAnnotationMatchWork", options.MaxAnnotationMatchWork, message: "PDF annotation matching exceeded the configured work limit.");
                if (representedLinks.Contains(linkIndex)) continue;
                PdfCore.PdfLogicalLinkAnnotation link = page.Links[linkIndex];
                if (!HasSameRectangle(annotation, link)) continue;
                if (!annotation.HasAction && link.IsInternalDestinationLink) hasDirectLinkDestination = true;
                if (!options.IncludeLinkAnnotations ||
                    !IsPrimaryLinkActionRepresented(annotation, link, selectedPageNumbers)) continue;
                representedLinks.Add(linkIndex);
                nextLinkIndex = linkIndex + 1;
                return true;
            }
        }

        return false;
    }

    private static bool IsPrimaryLinkActionRepresented(
        PdfCore.PdfAnnotation annotation,
        PdfCore.PdfLogicalLinkAnnotation link,
        ISet<int> selectedPageNumbers) {
        if (!annotation.HasAction) {
            if (link.DestinationPageNumber.HasValue) {
                return selectedPageNumbers.Contains(link.DestinationPageNumber.Value);
            }

            return !string.IsNullOrWhiteSpace(link.DestinationName);
        }

        if (string.Equals(annotation.ActionType, "URI", StringComparison.OrdinalIgnoreCase)) {
            return link.Uri is not null && IsSafeLinkUri(link.Uri);
        }

        if (string.Equals(annotation.ActionType, "GoTo", StringComparison.OrdinalIgnoreCase)) {
            if (link.DestinationPageNumber.HasValue) {
                return selectedPageNumbers.Contains(link.DestinationPageNumber.Value);
            }

            return !string.IsNullOrWhiteSpace(link.DestinationName);
        }

        return false;
    }

    private static bool HasSameRectangle(
        PdfCore.PdfAnnotation annotation,
        PdfCore.PdfLogicalLinkAnnotation link) {
        const double tolerance = 0.001D;
        return Math.Abs(annotation.X1 - link.X1) <= tolerance &&
            Math.Abs(annotation.Y1 - link.Y1) <= tolerance &&
            Math.Abs(annotation.X2 - link.X2) <= tolerance &&
            Math.Abs(annotation.Y2 - link.Y2) <= tolerance;
    }

    private static int CountAnnotationActions(IReadOnlyList<PdfCore.PdfLogicalPage> pages) {
        int count = 0;
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfCore.PdfLogicalPage page = pages[pageIndex];
            for (int annotationIndex = 0; annotationIndex < page.Annotations.Count; annotationIndex++) {
                PdfCore.PdfAnnotation annotation = page.Annotations[annotationIndex];
                if (annotation.HasAction) {
                    count++;
                }

                count += annotation.AdditionalActions.Count;
                count += annotation.ChainedActions.Count;
            }
        }

        return count;
    }

    private static bool AreAllDocumentPagesSelected(PdfCore.PdfDocumentReadResult document, IReadOnlyList<PdfCore.PdfLogicalPage> pages) {
        int sourcePageCount = document.SourcePageCount;
        if (sourcePageCount == 0 || pages.Count != sourcePageCount) {
            return false;
        }

        var seen = new HashSet<int>();
        for (int i = 0; i < pages.Count; i++) {
            int pageNumber = pages[i].PageNumber;
            if (pageNumber < 1 || pageNumber > sourcePageCount || !seen.Add(pageNumber)) {
                return false;
            }
        }

        return seen.Count == sourcePageCount;
    }

    private static bool HasScopedOpenAction(PdfCore.PdfDocumentOpenAction? openAction, IReadOnlyList<PdfCore.PdfLogicalPage> pages) {
        if (openAction is null) {
            return false;
        }

        if (!openAction.PageNumber.HasValue) {
            return true;
        }

        for (int i = 0; i < pages.Count; i++) {
            if (pages[i].PageNumber == openAction.PageNumber.Value) {
                return true;
            }
        }

        return false;
    }

    private static bool IsPotentiallyUnsafeActionType(string? actionType) =>
        string.Equals(actionType, "JavaScript", StringComparison.Ordinal) ||
        string.Equals(actionType, "Launch", StringComparison.Ordinal) ||
        string.Equals(actionType, "SubmitForm", StringComparison.Ordinal) ||
        string.Equals(actionType, "ImportData", StringComparison.Ordinal) ||
        string.Equals(actionType, "Movie", StringComparison.Ordinal) ||
        string.Equals(actionType, "RichMedia", StringComparison.Ordinal) ||
        string.Equals(actionType, "Rendition", StringComparison.Ordinal);

    private struct ActionDiagnosticSummary {
        public bool HasOpenAction { get; set; }

        public int PotentiallyUnsafeActionCount { get; private set; }

        public int JavaScriptActionCount { get; private set; }

        public int LaunchActionCount { get; private set; }

        public int SubmitFormActionCount { get; private set; }

        public int ImportDataActionCount { get; private set; }

        public int CatalogActionCount { get; set; }

        public int PageActionCount { get; set; }

        public int SelectedPageActionCount { get; set; }

        public int AnnotationActionCount { get; set; }

        public int SelectedAnnotationActionCount { get; set; }

        public void Add(string? actionType) {
            if (IsPotentiallyUnsafeActionType(actionType)) {
                PotentiallyUnsafeActionCount++;
            }

            if (string.Equals(actionType, "JavaScript", StringComparison.Ordinal)) {
                JavaScriptActionCount++;
            } else if (string.Equals(actionType, "Launch", StringComparison.Ordinal)) {
                LaunchActionCount++;
            } else if (string.Equals(actionType, "SubmitForm", StringComparison.Ordinal)) {
                SubmitFormActionCount++;
            } else if (string.Equals(actionType, "ImportData", StringComparison.Ordinal)) {
                ImportDataActionCount++;
            }
        }
    }

}
