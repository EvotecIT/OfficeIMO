using OfficeIMO.Html;

namespace OfficeIMO.Word.Html;

public static partial class WordHtmlConverterExtensions {
    /// <summary>Imports a prepared shared HTML document into Word and returns structured evidence.</summary>
    internal static HtmlToWordResult ConvertToWordWithEvidence(this HtmlConversionDocument document, HtmlWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        HtmlWordExportOptions resolved = ResolveWordOptionsForSharedDocument(document, options);
        HtmlToWordConverter.ValidateDocumentLimits(
            document.CreateSourceDocumentForConversion(), resolved);
        EnsureOfflineSynchronousImport(document, resolved);
        return ConvertToWordWithEvidenceAsync(document, resolved, cancellationToken).GetAwaiter().GetResult();
    }

    /// <summary>Asynchronously imports a prepared shared HTML document into Word and returns structured evidence.</summary>
    internal static async Task<HtmlToWordResult> ConvertToWordWithEvidenceAsync(
        this HtmlConversionDocument document,
        HtmlWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlWordExportOptions resolved = ResolveWordOptionsForSharedDocument(document, options);
        resolved.ConversionReport.AddRange(document.Diagnostics);
        document = ApplyThemeDefaultsForWord(document, resolved);
        HtmlToWordConverter.ValidateDocumentLimits(
            document.CreateSourceDocumentForConversion(), resolved);
        HtmlCssMediaContext mediaContext = GetWordMediaContext(document);
        HtmlEditableLayoutRegionKinds regionKinds =
            HtmlEditableLayoutRegionKinds.Positioned | HtmlEditableLayoutRegionKinds.Floating;
        var projectionOptions = new HtmlRenderOptions();
        projectionOptions.PageSize = ResolveWordProjectionPageSize(resolved);
        projectionOptions.ViewportWidth = projectionOptions.PageWidth;
        foreach (string stylesheet in resolved.StylesheetContents.Where(value => !string.IsNullOrWhiteSpace(value))) {
            projectionOptions.AdditionalStylesheets.Add(stylesheet);
        }
        bool externalStylesheetBoundary = HasExternalEditableLayoutStylesheetBoundary(document, resolved);
        bool externallyStyledLayoutCandidate = resolved.ImportEditableLayoutRegions
            && externalStylesheetBoundary
            && HasExternallyStyledLayoutCandidate(document);
        HtmlEditableLayoutProjection? editableLayout = null;
        if (resolved.ImportEditableLayoutRegions
            && !externalStylesheetBoundary
            && HtmlEditableLayoutProjector.MayContainEditableLayoutRegions(
                document, regionKinds, projectionOptions.AdditionalStylesheets)) {
            try {
                editableLayout = HtmlEditableLayoutProjector.ProjectPreservingMixedInlineContent(
                    document,
                    renderOptions: projectionOptions,
                    mediaContext: mediaContext,
                    regionKinds: regionKinds,
                     maximumEditableSurfaceNumber: mediaContext == HtmlCssMediaContext.Print ? 0 : 1,
                     maximumEditableContinuousSurfaceHeight: projectionOptions.PageHeight,
                    limits: resolved.Limits,
                    preserveRegionsBeforeForcedPageBreaks: true,
                    preserveUnrenderedSourceImages: true);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html && exception.Code != null) {
                HtmlToWordConverter.ThrowLimitExceeded(
                    resolved,
                    exception.Code!,
                    exception.Message,
                    exception.LimitName,
                    exception.Actual,
                    exception.Limit);
                throw;
            }
        }
        if (editableLayout != null) resolved.ConversionReport.AddRange(editableLayout.Diagnostics);
        var converter = new HtmlToWordConverter(mediaContext);
        WordDocument wordDocument = await converter.ConvertAsync(
            editableLayout == null
                ? CreateWordSourceDocument(document, resolved.ConversionReport)
                : PrepareWordSourceDocument(editableLayout.RemainingDocument, document, resolved.ConversionReport),
            resolved,
            cancellationToken).ConfigureAwait(false);
        if (externallyStyledLayoutCandidate && converter.HasAppliedExternalStylesheet) {
            resolved.ConversionReport.Add("OfficeIMO.Word.Html",
                HtmlEditableLayoutDiagnosticCodes.PlacementSimplified,
                "Word kept potential editable layout regions in semantic flow because external stylesheet sources are applied by the destination importer after shared projection.",
                OfficeDiagnosticSeverity.Warning, "stylesheet",
                "externalStylesheetSources=true; semanticFlow=true",
                OfficeConversionLossKind.Approximation);
        }
        if (editableLayout?.Regions.Count > 0) {
            await converter.AddEditableLayoutRegionsAsync(
                wordDocument, editableLayout, resolved, cancellationToken).ConfigureAwait(false);
        }
        return CreateResult(wordDocument, resolved);
    }

    private static bool HasExternalEditableLayoutStylesheetBoundary(
        HtmlConversionDocument document,
        HtmlWordExportOptions options) {
        if (options.StylesheetPaths.Any(path => !string.IsNullOrWhiteSpace(path))) return true;
        if (!options.IncludeDocumentStylesheetLinks) return false;
        AngleSharp.Html.Dom.IHtmlDocument source = document.CreateSourceDocumentForConversion();
        return source.QuerySelectorAll("link[rel~='stylesheet'][href]").Length > 0;
    }

    private static bool HasExternallyStyledLayoutCandidate(HtmlConversionDocument document) {
        AngleSharp.Html.Dom.IHtmlDocument source = document.CreateSourceDocumentForConversion();
        return source.QuerySelector("body *") != null;
    }

    private static OfficeIMO.OfficePageSize ResolveWordProjectionPageSize(HtmlWordExportOptions options) {
        WordPageSizeDefinition definition = ResolveWordPageSizeDefinition(options.DefaultPageSize);
        double widthInches = checked((uint)(definition.Width.ToTwips())) / 1440D;
        double heightInches = checked((uint)(definition.Height.ToTwips())) / 1440D;
        if (options.DefaultOrientation == OfficePageOrientation.Landscape) {
            (widthInches, heightInches) = (heightInches, widthInches);
        }
        return new OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Inches(widthInches), global::OfficeIMO.OfficeLength.Inches(heightInches));
    }

    private static WordPageSizeDefinition ResolveWordPageSizeDefinition(WordPaperSize? pageSize) =>
        pageSize.HasValue ? WordPageSize.GetDefinition(pageSize.Value) ?? WordPageSize.A4 : WordPageSize.A4;

    private static HtmlToWordResult CreateResult(WordDocument document, HtmlWordExportOptions options) {
        return new HtmlToWordResult(document, options.ConversionReport);
    }

    private static void EnsureOfflineSynchronousImport(HtmlConversionDocument document, HtmlWordExportOptions options) {
        if (HtmlToWordConverter.RequiresRemoteAccess(CreateWordSourceDocument(document, diagnostics: null), options)) {
            throw new InvalidOperationException(
                "Synchronous HTML-to-Word import is offline-only. Use the Async method when images or stylesheets require HTTP access.");
        }
    }

    private static AngleSharp.Html.Dom.IHtmlDocument CreateWordSourceDocument(
        HtmlConversionDocument document,
        HtmlDiagnosticReport? diagnostics) {
        AngleSharp.Html.Dom.IHtmlDocument source = document.CreateSourceDocumentForConversion();
        return PrepareWordSourceDocument(source, document, diagnostics);
    }

    private static AngleSharp.Html.Dom.IHtmlDocument PrepareWordSourceDocument(
        AngleSharp.Html.Dom.IHtmlDocument source,
        HtmlConversionDocument document,
        HtmlDiagnosticReport? diagnostics) {
        if (document.BaseUri != null) {
            AngleSharp.Dom.IElement? baseElement = source.QuerySelector("base[href]");
            if (baseElement == null) {
                baseElement = source.CreateElement("base");
                source.Head?.Prepend(baseElement);
            }

            // The shared HTML engine has already resolved relative/protocol-relative base elements
            // against the caller's page URI. Keep the adapter DOM on that canonical absolute base so
            // AngleSharp's document/element BaseUrl values drive every stylesheet and image path alike.
            baseElement.SetAttribute("href", document.BaseUri.AbsoluteUri);
        }
        HtmlCssMediaContext mediaContext = GetWordMediaContext(document);
        HtmlActiveMediaFilter.Filter(source, mediaContext, diagnostics);
        return source;
    }

    private static HtmlCssMediaContext GetWordMediaContext(HtmlConversionDocument document) =>
        document.ProfileContract.Profile == HtmlConversionProfile.HighFidelityPrint ? HtmlCssMediaContext.Print : HtmlCssMediaContext.Screen;
}
