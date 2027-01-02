using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// First-party browser-free HTML layout entry point shared by image and PDF adapters.
/// </summary>
public static class HtmlRenderEngine {
    // Raw text entry points remain internal for renderer-focused tests and low-level package code.
    // They delegate to the native source model so parsing, normalization, trust, and media filtering
    // still have one owner.
    internal static HtmlRenderDocument Render(string html, HtmlRenderOptions? options = null) =>
        Render(HtmlConversionDocument.Parse(html), options);

    // Renders a parsed HTML source into a backend-neutral continuous or paged visual document.
    internal static HtmlRenderDocument Render(
        HtmlConversionDocument document,
        HtmlRenderOptions? options = null) =>
        Render(document, options, CancellationToken.None);

    internal static HtmlRenderDocument Render(
        HtmlConversionDocument document,
        HtmlRenderOptions? options,
        CancellationToken cancellationToken) =>
        Render(
            document,
            HtmlRenderRequest.FromLegacy(options, HtmlRenderEncoder.DisplayList, HtmlRenderPageSet.All()),
            cancellationToken).Document;

    /// <summary>
    /// Resolves an explicit render request into a backend-neutral display list. The intended output
    /// adapter cannot change the request's CSS, layout, pagination, or page-set axes.
    /// </summary>
    public static HtmlRenderResult Render(
        HtmlConversionDocument document,
        HtmlRenderRequest request,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(request);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlRenderOptions resolved = PrepareOptions(document, request);
        return ExecuteWithDeadline(resolved, cancellationToken,
            operationCancellationToken => ExecuteCore(document, request, resolved, operationCancellationToken));
    }

    /// <summary>
    /// Renders a bounded embedded viewport using its parent operation's resource ledger.
    /// Resources are not prefetched: nested viewports cannot invoke the parent's resolvers.
    /// </summary>
    internal static HtmlRenderDocument RenderEmbedded(
        HtmlConversionDocument document,
        HtmlRenderOptions options,
        HtmlResourceSession resources,
        CancellationToken cancellationToken) {
        var request = HtmlRenderRequest.FromLegacy(options, HtmlRenderEncoder.DisplayList, HtmlRenderPageSet.All());
        HtmlRenderOptions resolved = PrepareOptions(document, request);
        return ExecuteCore(document, request, resolved, cancellationToken, resources).Document;
    }

    /// <summary>
    /// Renders a prepared HTML DOM without reparsing source text or mutating the caller's document.
    /// </summary>
    internal static HtmlRenderDocument Render(IHtmlDocument document, HtmlRenderOptions? options = null) =>
        Render(document, options, HtmlConversionLimits.Default,
            sourceAlreadyValidated: false, cancellationToken: CancellationToken.None);

    /// <summary>
    /// Renders a prepared DOM that already passed the owning conversion document's source checks.
    /// The supplied limits remain authoritative for DOM and CSS complexity during the render pass.
    /// </summary>
    internal static HtmlRenderDocument Render(
        IHtmlDocument document,
        HtmlRenderOptions? options,
        HtmlConversionLimits limits) =>
        Render(document, options, limits, sourceAlreadyValidated: true,
            cancellationToken: CancellationToken.None);

    /// <summary>
    /// Renders a prepared DOM under the owning conversion document's base URI, URL policies,
    /// and validated complexity limits.
    /// </summary>
    internal static HtmlRenderDocument Render(
        IHtmlDocument document,
        HtmlRenderOptions? options,
        HtmlConversionDocument owningDocument) {
        ArgumentNullException.ThrowIfNull(owningDocument);
        return Render(document, options, owningDocument, owningDocument.Limits);
    }

    /// <summary>
    /// Renders a prepared DOM under its owning document policies and an adapter-intersected limit profile.
    /// </summary>
    internal static HtmlRenderDocument Render(
        IHtmlDocument document,
        HtmlRenderOptions? options,
        HtmlConversionDocument owningDocument,
        HtmlConversionLimits limits) {
        ArgumentNullException.ThrowIfNull(owningDocument);
        ArgumentNullException.ThrowIfNull(limits);
        HtmlRenderOptions resolved = options?.Clone() ?? new HtmlRenderOptions();
        resolved.BaseUri ??= owningDocument.BaseUri;
        ApplyDocumentPolicies(owningDocument, resolved);
        return Render(document, resolved, HtmlConversionLimits.Intersect(owningDocument.Limits, limits));
    }

    internal static HtmlRenderDocument Render(
        IHtmlDocument document,
        HtmlRenderOptions? options,
        CancellationToken cancellationToken) =>
        Render(document, options, HtmlConversionLimits.Default,
            sourceAlreadyValidated: false, cancellationToken);

    private static HtmlRenderDocument Render(
        IHtmlDocument document,
        HtmlRenderOptions? options,
        HtmlConversionLimits limits,
        bool sourceAlreadyValidated,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(limits);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlRenderOptions resolved = options?.Clone() ?? new HtmlRenderOptions();
        HtmlConversionLimits effectiveLimits = limits.Clone();
        effectiveLimits.Validate();
        if (sourceAlreadyValidated) {
            resolved.MaxHtmlNodes = Math.Min(
                resolved.MaxHtmlNodes,
                effectiveLimits.MaxHtmlNodes ?? int.MaxValue);
        }
        resolved.Validate();
        return ExecuteWithDeadline(resolved, cancellationToken, operationCancellationToken => {
            IHtmlDocument renderDocument = HtmlDocumentParser.CloneDocument(document, operationCancellationToken);
            HtmlRenderInputGuard.ValidateFormState(null, renderDocument, resolved, operationCancellationToken);
            HtmlEditableLayoutProjector.CopyMarkers(document, renderDocument);
            if (!sourceAlreadyValidated) {
                HtmlRenderInputGuard.ValidateSource(
                    renderDocument.DocumentElement?.OuterHtml ?? string.Empty,
                    resolved);
            }
            return RenderDocument(
                renderDocument,
                resolved,
                initialDiagnostics: null,
                effectiveLimits,
                operationCancellationToken);
        });
    }

    private static HtmlRenderDocument RenderDocument(
        IHtmlDocument document,
        HtmlRenderOptions resolved,
        IEnumerable<HtmlDiagnostic>? initialDiagnostics,
        HtmlConversionLimits limits,
        CancellationToken cancellationToken,
        HtmlResourceSession? sharedResources = null) {
        resolved.ResponsiveImageCandidateLimit = limits.MaxResponsiveImageCandidates;
        resolved.ResponsiveImageSizesCharacterLimit = limits.MaxResponsiveImageSizesCharacters;
        var diagnostics = new HtmlDiagnosticReport();
        if (initialDiagnostics != null) diagnostics.AddRange(initialDiagnostics);
        HtmlSerializedShadowRootProjector.Apply(document, resolved, diagnostics, cancellationToken);
        HtmlRenderAdditionalStylesheetApplier.Apply(document, resolved.AdditionalStylesheets.ToList());
        HtmlCssRuleBlockScanner.ValidateDocument(document, limits);
        resolved.DocumentNodeCount = HtmlRenderInputGuard.MeasureDocument(document, resolved, cancellationToken);
        var resourceOptions = new HtmlResourcePipelineOptions {
            BaseUri = resolved.BaseUri,
            UrlPolicy = (resolved.UrlPolicy ?? HtmlUrlPolicy.CreateOfficeIMOProfile()).Clone(),
            ResourceUrlPolicy = resolved.GetResourceUrlPolicy().Clone(),
            Limits = limits.Clone(),
            MaxResponsiveImageCandidates = resolved.ResponsiveImageCandidateLimit,
            MaxResponsiveImageSizesCharacters = resolved.ResponsiveImageSizesCharacterLimit,
            MediaContext = resolved.MediaContext,
            MediaWidth = resolved.CssMediaWidth,
            MediaHeight = resolved.CssMediaHeight,
            DevicePixelRatio = resolved.MediaFeatures.ResolutionDpi / HtmlRenderOptions.CssPixelsPerInch,
            DefaultFontSize = resolved.DefaultFontSize,
            MediaFeatures = resolved.MediaFeatures.Clone(),
            IncludeDocumentIcons = false,
            DeferPageMarginBackgrounds = true,
            LoadsFontFaces = true,
            CancellationToken = cancellationToken
        };
        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(document, resourceOptions);
        cancellationToken.ThrowIfCancellationRequested();
        diagnostics.AddRange(manifest.Diagnostics);
        HtmlCssByteBudget cssBudget = HtmlRenderStylesheetApplier.CreateBudget(document, limits, resolved);
        HtmlResourceSession resources = sharedResources ?? HtmlRenderResourceLoader.Load(
            manifest,
            resolved,
            diagnostics,
            limits,
            cancellationToken,
            cssBudget, deferPageMarginBackgrounds: true);
        if (sharedResources == null) resources.DeferMissingCssImageLoss();
        cancellationToken.ThrowIfCancellationRequested();
        HtmlRenderStylesheetApplier.Apply(document, resources, resolved, limits, cssBudget, diagnostics);
        HtmlCssRuleBlockScanner.ValidateDocument(document, limits);
        AddPendingStylesheetDiagnostics(manifest, resources, diagnostics);
        HtmlRenderFontFaceLoader fontFaces = HtmlRenderFontFaceLoader.Read(document, resources, resolved, limits, diagnostics);
        HtmlCssPageRuleSet pageRules = HtmlCssPageSettingsResolver.Apply(document, resolved, diagnostics, limits, cancellationToken);
        resolved.Validate();
        var operationBudget = new HtmlRenderOperationBudget();
        HtmlComputedStyleSet styles = HtmlComputedStyleEngine.ComputeForRendering(document, resolved, limits);
        if (HtmlCssPrintFitResolver.TryApplyWideRoot(document, styles, pageRules, resolved, cancellationToken)) {
            resolved.Validate();
            styles = HtmlComputedStyleEngine.ComputeForRendering(document, resolved, limits);
        }
        OfficeIMO.Drawing.OfficeFontFaceCollection fonts = fontFaces.Load(document, styles, pageRules, cancellationToken, out HtmlRenderFontFaceUsage fontUsage);
        fonts.AddRange(resolved.Fonts);
        if (sharedResources == null)
            HtmlRenderResourceLoader.LoadGeneratedBackgrounds(document, pageRules, styles, resourceOptions, resolved, resources, limits, cancellationToken);
        HtmlRenderSystemFontLoader.Load(document, styles, fonts, resolved, resources, diagnostics, cancellationToken, pageRules);
        cancellationToken.ThrowIfCancellationRequested();
        int imagesMissingNames = HtmlAccessibilitySourceInspection.CountImagesMissingNames(document, styles.Elements, cancellationToken);
        HtmlRenderDocument rendered = LayOutWithContainerSizes(styles, current => new HtmlRenderLayoutEngine(
            document,
            current,
            resolved,
            diagnostics,
            resources,
            pageRules,
            fonts,
            limits: limits,
            operationBudget: operationBudget,
            cancellationToken: cancellationToken, fontUsage: fontUsage), diagnostics, document, resolved, limits,
            current => fontFaces.LoadAdditionalStyles(document, current, pageRules, cancellationToken));
        if (resolved.FlowPlacement != null) rendered = HtmlRenderLayoutEngine.NameOwnFonts(rendered, fontUsage, resolved.Fonts, cancellationToken);
        return CompleteRender(rendered.WithSourceAccessibilityEvidence(imagesMissingNames), resolved);
    }

    // Renders a parsed HTML source while asynchronously resolving policy-approved external resources through the configured resolver.
    internal static async Task<HtmlRenderDocument> RenderAsync(HtmlConversionDocument document, HtmlRenderOptions? options = null, CancellationToken cancellationToken = default) =>
        (await RenderAsync(
            document,
            HtmlRenderRequest.FromLegacy(options, HtmlRenderEncoder.DisplayList, HtmlRenderPageSet.All()),
            cancellationToken).ConfigureAwait(false)).Document;

    /// <summary>
    /// Asynchronously resolves resources and prepares an explicit render request as one retained
    /// backend-neutral result.
    /// </summary>
    public static async Task<HtmlRenderResult> RenderAsync(
        HtmlConversionDocument document,
        HtmlRenderRequest request,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(request);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlRenderOptions resolved = PrepareOptions(document, request);
        return await ExecuteWithDeadlineAsync(resolved, cancellationToken,
            operationCancellationToken => ExecuteCoreAsync(document, request, resolved, operationCancellationToken))
            .ConfigureAwait(false);
    }

    internal static HtmlRenderOptions PrepareOptions(HtmlConversionDocument document, HtmlRenderRequest request) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(request);
        HtmlRenderOptions resolved;
        if (request.Encoder is HtmlRenderEncoder.Png or HtmlRenderEncoder.Jpeg
            or HtmlRenderEncoder.Tiff or HtmlRenderEncoder.Webp or HtmlRenderEncoder.Svg) {
            // Image encoders measure and paint text through the PDF engine.
            resolved = request.Options is IHtmlPrintRenderOptions print
                ? print.PrepareRenderOptions(request)
                : throw new ArgumentException("Image encoders measure and paint text through the PDF engine. Reference OfficeIMO.Html.Pdf and pass HtmlPdfExportOptions, or HtmlPdfExportOptions.ForImageExport(options) to keep these options' resource policy.", nameof(request));
        } else {
            resolved = request.Encoder == HtmlRenderEncoder.DisplayList && request.Options is IHtmlPrintRenderOptions print
                ? print.PrepareRenderOptions(request)
                : request.ResolveOptions();
        }
        resolved.BaseUri ??= document.BaseUri;
        ApplyDocumentPolicies(document, resolved);
        resolved.Validate();
        return resolved;
    }

    // Mark only the isolated render DOM; preserve the authored source document.
    internal static HtmlRenderDocument RenderForRegionInspection(
        HtmlConversionDocument document, HtmlRenderOptions? options, IReadOnlyList<string> regionIds,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        var request = HtmlRenderRequest.FromLegacy(options, HtmlRenderEncoder.DisplayList, HtmlRenderPageSet.All());
        HtmlRenderOptions resolved = PrepareOptions(document, request);
        if (regionIds.Count > 0) resolved.EnableEditableLayoutRegions = true;
        return ExecuteWithDeadline(resolved, cancellationToken,
            operationCancellationToken => ExecuteCore(document, request, resolved, operationCancellationToken,
                regionIds: regionIds).Document);
    }

    internal static HtmlRenderResult ExecuteCore(
        HtmlConversionDocument document,
        HtmlRenderRequest request,
        HtmlRenderOptions resolved,
        CancellationToken cancellationToken,
        HtmlResourceSession? sharedResources = null,
        IReadOnlyList<string>? regionIds = null) {
        HtmlRenderInputGuard.ValidateSource(document.SourceHtml, resolved);
        cancellationToken.ThrowIfCancellationRequested();
        IHtmlDocument renderDocument = document.CreateDocumentForRendering();
        if (regionIds != null && regionIds.Count > 0) {
            var identifiedElements = renderDocument.QuerySelectorAll("[id]").ToLookup(e => e.Id, StringComparer.Ordinal);
            foreach (string id in regionIds) {
                cancellationToken.ThrowIfCancellationRequested();
                var matches = identifiedElements[id].ToArray();
                if (matches.Length != 1) throw new InvalidDataException("Region inspection requires one element with id: " + id);
                HtmlEditableLayoutProjector.SetRegionSourceKey(matches[0], id);
            }
        }
        HtmlRenderInputGuard.ValidateFormState(document.SourceHtml.Length, renderDocument, resolved, cancellationToken);
        HtmlRenderDocument rendered = RenderDocument(
            renderDocument, resolved, initialDiagnostics: null, document.Limits, cancellationToken, sharedResources);
        return HtmlRenderRequestProcessor.Complete(request, rendered, resolved, cancellationToken);
    }

    internal static async Task<HtmlRenderResult> ExecuteCoreAsync(
        HtmlConversionDocument document,
        HtmlRenderRequest request,
        HtmlRenderOptions resolved,
        CancellationToken cancellationToken) {
        HtmlRenderInputGuard.ValidateSource(document.SourceHtml, resolved);
        cancellationToken.ThrowIfCancellationRequested();
        IHtmlDocument renderDocument = document.CreateDocumentForRendering();
        HtmlRenderInputGuard.ValidateFormState(document.SourceHtml.Length, renderDocument, resolved, cancellationToken);
        HtmlRenderDocument rendered = await RenderDocumentAsync(
            renderDocument, resolved, initialDiagnostics: null, document.Limits, cancellationToken).ConfigureAwait(false);
        return HtmlRenderRequestProcessor.Complete(request, rendered, resolved, cancellationToken);
    }

    internal static Task<HtmlRenderDocument> RenderAsync(string html, HtmlRenderOptions? options = null, CancellationToken cancellationToken = default) =>
        RenderAsync(HtmlConversionDocument.Parse(html), options, cancellationToken);

    /// <summary>
    /// Renders a prepared HTML DOM while resolving resources without reparsing or mutating the caller's document.
    /// </summary>
    internal static async Task<HtmlRenderDocument> RenderAsync(IHtmlDocument document, HtmlRenderOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlRenderOptions resolved = options?.Clone() ?? new HtmlRenderOptions();
        resolved.Validate();
        return await ExecuteWithDeadlineAsync(resolved, cancellationToken, async operationCancellationToken => {
            IHtmlDocument renderDocument = HtmlDocumentParser.CloneDocument(document, operationCancellationToken);
            HtmlRenderInputGuard.ValidateFormState(null, renderDocument, resolved, operationCancellationToken);
            HtmlRenderInputGuard.ValidateSource(renderDocument.DocumentElement?.OuterHtml ?? string.Empty, resolved);
            return await RenderDocumentAsync(
                renderDocument,
                resolved,
                initialDiagnostics: null,
                HtmlConversionLimits.Default,
                operationCancellationToken).ConfigureAwait(false);
        }).ConfigureAwait(false);
    }

    private static async Task<HtmlRenderDocument> RenderDocumentAsync(
        IHtmlDocument document,
        HtmlRenderOptions resolved,
        IEnumerable<HtmlDiagnostic>? initialDiagnostics,
        HtmlConversionLimits limits,
        CancellationToken cancellationToken) {
        resolved.ResponsiveImageCandidateLimit = limits.MaxResponsiveImageCandidates;
        resolved.ResponsiveImageSizesCharacterLimit = limits.MaxResponsiveImageSizesCharacters;
        var diagnostics = new HtmlDiagnosticReport();
        if (initialDiagnostics != null) diagnostics.AddRange(initialDiagnostics);
        HtmlSerializedShadowRootProjector.Apply(document, resolved, diagnostics, cancellationToken);
        HtmlRenderAdditionalStylesheetApplier.Apply(document, resolved.AdditionalStylesheets.ToList());
        HtmlCssRuleBlockScanner.ValidateDocument(document, limits);
        resolved.DocumentNodeCount = HtmlRenderInputGuard.MeasureDocument(document, resolved, cancellationToken);
        var resourceOptions = new HtmlResourcePipelineOptions {
            BaseUri = resolved.BaseUri,
            UrlPolicy = (resolved.UrlPolicy ?? HtmlUrlPolicy.CreateOfficeIMOProfile()).Clone(),
            ResourceUrlPolicy = resolved.GetResourceUrlPolicy().Clone(),
            Limits = limits.Clone(),
            MaxResponsiveImageCandidates = resolved.ResponsiveImageCandidateLimit,
            MaxResponsiveImageSizesCharacters = resolved.ResponsiveImageSizesCharacterLimit,
            MediaContext = resolved.MediaContext,
            MediaWidth = resolved.CssMediaWidth,
            MediaHeight = resolved.CssMediaHeight,
            DevicePixelRatio = resolved.MediaFeatures.ResolutionDpi / HtmlRenderOptions.CssPixelsPerInch,
            DefaultFontSize = resolved.DefaultFontSize,
            MediaFeatures = resolved.MediaFeatures.Clone(),
            IncludeDocumentIcons = false,
            DeferPageMarginBackgrounds = true,
            LoadsFontFaces = true,
            CancellationToken = cancellationToken
        };
        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(document, resourceOptions);
        diagnostics.AddRange(manifest.Diagnostics);
        HtmlCssByteBudget cssBudget = HtmlRenderStylesheetApplier.CreateBudget(document, limits, resolved);
        HtmlResourceSession resources = await HtmlRenderResourceLoader.LoadAsync(manifest, resolved, diagnostics, limits, cancellationToken, cssBudget,
            deferPageMarginBackgrounds: true).ConfigureAwait(false);
        resources.DeferMissingCssImageLoss();
        cancellationToken.ThrowIfCancellationRequested();
        HtmlRenderStylesheetApplier.Apply(document, resources, resolved, limits, cssBudget, diagnostics);
        HtmlCssRuleBlockScanner.ValidateDocument(document, limits);
        AddPendingStylesheetDiagnostics(manifest, resources, diagnostics);
        HtmlRenderFontFaceLoader fontFaces = HtmlRenderFontFaceLoader.Read(document, resources, resolved, limits, diagnostics);
        HtmlCssPageRuleSet pageRules = HtmlCssPageSettingsResolver.Apply(document, resolved, diagnostics, limits, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        resolved.Validate();
        var operationBudget = new HtmlRenderOperationBudget();
        HtmlComputedStyleSet styles = HtmlComputedStyleEngine.ComputeForRendering(document, resolved, limits);
        if (HtmlCssPrintFitResolver.TryApplyWideRoot(document, styles, pageRules, resolved, cancellationToken)) {
            resolved.Validate();
            styles = HtmlComputedStyleEngine.ComputeForRendering(document, resolved, limits);
        }
        OfficeIMO.Drawing.OfficeFontFaceCollection fonts = fontFaces.Load(document, styles, pageRules, cancellationToken, out HtmlRenderFontFaceUsage fontUsage);
        fonts.AddRange(resolved.Fonts);
        await HtmlRenderResourceLoader.LoadGeneratedBackgroundsAsync(document, pageRules, styles, resourceOptions, resolved, resources, limits, cancellationToken).ConfigureAwait(false);
        HtmlRenderSystemFontLoader.Load(document, styles, fonts, resolved, resources, diagnostics, cancellationToken, pageRules);
        cancellationToken.ThrowIfCancellationRequested();
        int imagesMissingNames = HtmlAccessibilitySourceInspection.CountImagesMissingNames(document, styles.Elements, cancellationToken);
        HtmlRenderDocument rendered = LayOutWithContainerSizes(styles, current => new HtmlRenderLayoutEngine(document, current, resolved, diagnostics, resources, pageRules, fonts,
            limits: limits, operationBudget: operationBudget, cancellationToken: cancellationToken, fontUsage: fontUsage), diagnostics, document, resolved, limits,
            current => fontFaces.LoadAdditionalStyles(document, current, pageRules, cancellationToken));
        return CompleteRender(rendered.WithSourceAccessibilityEvidence(imagesMissingNames), resolved);
    }

    internal static HtmlRenderDocument RenderHtml(this string html, HtmlRenderOptions? options = null) => Render(html, options);

    internal static Task<HtmlRenderDocument> RenderHtmlAsync(this string html, HtmlRenderOptions? options = null, CancellationToken cancellationToken = default) =>
        RenderAsync(html, options, cancellationToken);

    /// <summary>
    /// Style resolution can only estimate a query container's width, and flex or grid sizing decides it
    /// during layout. When an estimate was wrong, styles are recomputed once from the measured widths.
    /// </summary>
    private static HtmlRenderDocument LayOutWithContainerSizes(
        HtmlComputedStyleSet styles,
        Func<HtmlComputedStyleSet, HtmlRenderLayoutEngine> createEngine,
        HtmlDiagnosticReport diagnostics,
        IHtmlDocument document,
        HtmlRenderOptions resolved,
        HtmlConversionLimits limits,
        Action<HtmlComputedStyleSet> loadAdditionalFonts) {
        HtmlDiagnosticReport before = diagnostics.Snapshot();
        HtmlRenderLayoutEngine engine = createEngine(styles);
        HtmlRenderDocument rendered = engine.Render();
        if (!engine.ContainerEstimatesDiffer(styles)) return rendered;
        resolved.ContainerInlineSizes = engine.MeasuredContainerWidths;
        diagnostics.Clear();
        diagnostics.AddRange(before);
        styles = HtmlComputedStyleEngine.ComputeForRendering(document, resolved, limits);
        loadAdditionalFonts(styles);
        return createEngine(styles).Render();
    }

    private static HtmlRenderDocument CompleteRender(HtmlRenderDocument rendered, HtmlRenderOptions options) {
        if (options.LossPolicy == OfficeLossPolicy.Fail) rendered.ThrowIfLoss();
        return rendered;
    }

    internal static T ExecuteWithDeadline<T>(
        HtmlRenderOptions options,
        CancellationToken callerCancellationToken,
        Func<CancellationToken, T> operation,
        bool savesOutput = false) {
        using OfficeIMO.Drawing.OfficeImageExportExecutionScope execution =
            OfficeIMO.Drawing.OfficeImageExportExecutionScope.Start(options.RenderTimeout, callerCancellationToken);
        try {
            T result = operation(execution.Token);
            // A save that returned has written its whole document, so it is no longer reported as canceled.
            if (!savesOutput) execution.ThrowIfCancellationRequested();
            return result;
        } catch (OperationCanceledException exception) when (execution.IsTimeoutCancellation(exception)) {
            throw execution.CreateTimeoutException(exception);
        }
    }

    internal static async Task<T> ExecuteWithDeadlineAsync<T>(
        HtmlRenderOptions options,
        CancellationToken callerCancellationToken,
        Func<CancellationToken, Task<T>> operation,
        bool savesOutput = false) {
        using OfficeIMO.Drawing.OfficeImageExportExecutionScope execution =
            OfficeIMO.Drawing.OfficeImageExportExecutionScope.Start(options.RenderTimeout, callerCancellationToken);
        try {
            T result = await operation(execution.Token).ConfigureAwait(false);
            // A save that returned has written its whole document, so it is no longer reported as canceled.
            if (!savesOutput) execution.ThrowIfCancellationRequested();
            return result;
        } catch (OperationCanceledException exception) when (execution.IsTimeoutCancellation(exception)) {
            throw execution.CreateTimeoutException(exception);
        }
    }

    internal static void ApplyDocumentPolicies(HtmlConversionDocument document, HtmlRenderOptions options) {
        HtmlUrlPolicy requestedHyperlinkPolicy = options.UrlPolicy ?? HtmlUrlPolicy.CreateOfficeIMOProfile();
        HtmlUrlPolicy requestedResourcePolicy = options.ResourceUrlPolicy ?? requestedHyperlinkPolicy;
        options.UrlPolicy = HtmlUrlPolicy.Intersect(document.HyperlinkUrlPolicy, requestedHyperlinkPolicy);
        HtmlUrlPolicy documentResourcePolicy = document.ResourceUrlPolicy;
        if (options.HostAllowsLocalResourcesUnderBase && document.UsesDefaultResourceUrlPolicy
            && RejectsFileUrls(documentResourcePolicy)
            && TryGetLocalResourceRoot(document.LocalResourceBoundaryUri, out string root)) {
            documentResourcePolicy = AdmitLocalResourcesUnder(documentResourcePolicy, root);
        }
        options.ResourceUrlPolicy = HtmlUrlPolicy.Intersect(documentResourcePolicy, requestedResourcePolicy);
    }

    private static bool RejectsFileUrls(HtmlUrlPolicy policy) =>
        policy.DisallowFileUrls || policy.RestrictUrlSchemes && !policy.AllowedUrlSchemes.Contains(Uri.UriSchemeFile);

    // The directory that holds a document loaded from a file, with a trailing separator. It comes from the load
    // location, never from a <base> element, so the document cannot move its own boundary.
    private static bool TryGetLocalResourceRoot(Uri? baseUri, out string root) {
        root = string.Empty;
        if (baseUri == null || !baseUri.IsAbsoluteUri || !baseUri.IsFile) return false;
        string? directory = Path.GetDirectoryName(Path.GetFullPath(baseUri.LocalPath));
        if (string.IsNullOrEmpty(directory)) return false;
        root = directory!.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? directory : directory + Path.DirectorySeparatorChar;
        return true;
    }

    // A host that grants local file access lets a document with the default policy read file: resources next
    // to it. Files outside that directory stay rejected, as do all other schemes the default policy rejects.
    private static HtmlUrlPolicy AdmitLocalResourcesUnder(HtmlUrlPolicy policy, string root) {
        HtmlUrlPolicy admitted = policy.Clone();
        admitted.DisallowFileUrls = false;
        if (admitted.RestrictUrlSchemes) admitted.AllowedUrlSchemes.Add(Uri.UriSchemeFile);
        Func<string, string?>? previous = admitted.ResolvedUrlTransform;
        StringComparison comparison = Path.DirectorySeparatorChar == '\\'
            ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        admitted.ResolvedUrlTransform = value => {
            if (Uri.TryCreate(value, UriKind.Absolute, out Uri? uri) && uri.IsFile) {
                string path;
                try {
                    path = Path.GetFullPath(uri.LocalPath);
                } catch (Exception exception) when (exception is ArgumentException or NotSupportedException or PathTooLongException) {
                    return null;
                }
                if (!path.StartsWith(root, comparison) || PassesThroughLink(root, path)) return null;
            }
            return previous == null ? value : previous(value);
        };
        return admitted;
    }

    // A symbolic link or junction below the root could point outside it, so any link between the root and the
    // file rejects the resource. A path that cannot be inspected is rejected too.
    private static bool PassesThroughLink(string root, string path) {
        try {
            string current = path;
            while (current.Length > root.Length) {
                if (File.Exists(current) || Directory.Exists(current)) {
                    if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0) return true;
                }
                string? parent = Path.GetDirectoryName(current);
                if (string.IsNullOrEmpty(parent) || parent!.Length >= current.Length) break;
                current = parent;
            }
            return false;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException) {
            return true;
        }
    }

    internal static void AddPendingStylesheetDiagnostics(HtmlResourceManifest manifest, HtmlResourceSession resources, HtmlDiagnosticReport diagnostics) {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (HtmlResourceReference reference in manifest.Resources) {
            if (!reference.IsAllowed
                || reference.Kind != HtmlResourceKind.Stylesheet
                || reference.ResolvedSource.Length == 0
                || resources.TryGet(reference.Source, reference.ResolvedSource, out _)
                || resources.WasAttempted(reference.Source, reference.ResolvedSource)
                || !seen.Add(reference.ResolvedSource)) {
                continue;
            }

            diagnostics.Add(
                "OfficeIMO.Html.Renderer",
                HtmlRenderDiagnosticCodes.ExternalStylesheetPending,
                "An external stylesheet was not loaded; use the asynchronous renderer with a resource resolver.",
                OfficeDiagnosticSeverity.Warning,
                reference.Source,
                reference.ResolvedSource,
                OfficeConversionLossKind.Omission);
        }
    }
}
