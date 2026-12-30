using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    internal const double PointsPerCssPixel = 72D / HtmlRenderOptions.CssPixelsPerInch;
    private const int MaximumSystemFontFamilyCandidates = 512;
    private const int MaximumLoadedSystemFontFamilies = 32;
    private const int MaximumCssFontFamilyCandidates = 32;

    internal static HtmlPdfRenderResult Convert(HtmlConversionDocument document, HtmlPdfExportOptions options, CancellationToken cancellationToken = default) {
        HtmlRenderRequest request = HtmlRenderRequest.FromLegacy(
            options, HtmlRenderEncoder.Pdf, HtmlRenderPageSet.All(), forcePrintPaged: true);
        return Convert(document, request, options, cancellationToken);
    }

    internal static async Task<HtmlPdfRenderResult> ConvertAsync(HtmlConversionDocument document, HtmlPdfExportOptions options, CancellationToken cancellationToken) {
        HtmlRenderRequest request = HtmlRenderRequest.FromLegacy(
            options, HtmlRenderEncoder.Pdf, HtmlRenderPageSet.All(), forcePrintPaged: true);
        return await ConvertAsync(document, request, options, cancellationToken).ConfigureAwait(false);
    }

    internal static HtmlPdfRenderResult Convert(
        HtmlConversionDocument document,
        HtmlRenderRequest request,
        HtmlPdfExportOptions options,
        CancellationToken cancellationToken = default) {
        PreparedPdfRequest prepared = PrepareRequest(request, options);
        HtmlRenderOptions resolved = HtmlRenderEngine.PrepareOptions(document, prepared.Request);
        return HtmlRenderEngine.ExecuteWithDeadline(resolved, cancellationToken,
            operationCancellationToken => ConvertCore(
                document, prepared, resolved, operationCancellationToken));
    }

    internal static async Task<HtmlPdfRenderResult> ConvertAsync(
        HtmlConversionDocument document,
        HtmlRenderRequest request,
        HtmlPdfExportOptions options,
        CancellationToken cancellationToken) {
        PreparedPdfRequest prepared = PrepareRequest(request, options);
        HtmlRenderOptions resolved = HtmlRenderEngine.PrepareOptions(document, prepared.Request);
        return await HtmlRenderEngine.ExecuteWithDeadlineAsync(resolved, cancellationToken,
            operationCancellationToken => ConvertCoreAsync(
                document, prepared, resolved, operationCancellationToken)).ConfigureAwait(false);
    }

    internal static HtmlRenderOptions ResolveRenderOptions(HtmlPdfExportOptions options) {
        HtmlRenderRequest request = HtmlRenderRequest.FromLegacy(
            options, HtmlRenderEncoder.Pdf, HtmlRenderPageSet.All(), forcePrintPaged: true);
        return PrepareRequest(request, options).Request.ResolveOptions();
    }

    // Image encoders use exactly the PDF font measurement and print-fitting policy.
    // Keep the original request axes and selection; only the encoder changes here.
    /// <summary>Applies PDF font and resource policy to image and display-list requests.</summary>
    internal static HtmlRenderOptions PrepareNonPdfOptions(HtmlRenderRequest request) {
        HtmlRenderOptions source = request.Options;
        var options = new HtmlPdfExportOptions(source) { UsesBrowserBlockSpacing = false };
        bool preserveHtmlResourcePolicy = source is not HtmlPdfExportOptions pdfSource || pdfSource.PreservesHtmlResourcePolicy;
        if (preserveHtmlResourcePolicy) {
            // Retained EPUB, email and site-bundle resolvers already enforce their
            // container boundary. Preparing PDF fonts must not replace that policy.
            options.UrlPolicy = source.UrlPolicy.Clone();
            options.ResourceUrlPolicy = source.GetResourceUrlPolicy().Clone();
        }
        return PrepareRequest(request.WithOptions(options), options, allowNonPdfEncoder: true,
            preserveHtmlResourcePolicy: preserveHtmlResourcePolicy).Request.ResolveOptions();
    }

    private static PreparedPdfRequest PrepareRequest(HtmlRenderRequest request, HtmlPdfExportOptions options,
        bool allowNonPdfEncoder = false, bool preserveHtmlResourcePolicy = false) {
        ArgumentNullException.ThrowIfNull(request);
        ArgumentNullException.ThrowIfNull(options);
        if (request.Encoder != HtmlRenderEncoder.Pdf && !allowNonPdfEncoder) {
            throw new ArgumentException("HTML-to-PDF conversion requires the Pdf render encoder.", nameof(request));
        }
        // The first conversion looks up installed fonts below, which leaves room to prepare the style engine meanwhile.
        HtmlComputedStyleEngine.BeginInitialization();
        HtmlPdfExportOptions renderOptions = new HtmlPdfExportOptions(request.Options);
        CopyAdapterOptions(options, renderOptions);
        // PdfOptions owns the shaping provider when it sets one; layout and paint use the same provider.
        if (options.PdfOptions.TextShapingProvider != null) renderOptions.TextShapingProvider = options.PdfOptions.TextShapingProvider;
        renderOptions.PdfOptions.TextShapingProvider = renderOptions.TextShapingProvider;
        renderOptions.PdfOutputByteLimit = request.Encoder == HtmlRenderEncoder.Pdf ? options.MaxOutputBytes : null;
        ApplyPrintLayoutWidth(request, renderOptions);
        renderOptions.AutoFitWidePrintRoot = renderOptions.AutoFitWidePrintContent
            && renderOptions.PrintLayoutWidthCssPixels == null
            && request.Profile == HtmlRenderIntentProfile.PrintPaged;
        PdfCore.PdfCreateOptions measurementOptions = options.PdfOptions.Clone();
        measurementOptions.TextShapingLanguageOverride = options.TextShapingLanguage;
        measurementOptions.TextShapingMode(options.TextShapingMode).TextShapingProvider(renderOptions.TextShapingProvider);
        if (options.ConfiguredFontFamily is { } fontFamily) {
            measurementOptions.RegisterFontFamily(PdfCore.PdfStandardFont.Helvetica, fontFamily);
            RegisterExplicitCssFontFamily(measurementOptions, fontFamily);
        }
        if (renderOptions.LibrarySelectedDefaultFontFamily != null) {
            measurementOptions.RegisterFontFamily(PdfCore.PdfStandardFont.Helvetica,
                renderOptions.LibrarySelectedDefaultFontFamily);
        }
        ApplyLibraryDefaultFontEmbedding(options, measurementOptions);
        HtmlComputedStyleEngine.CompleteInitialization();
        renderOptions.SystemFontFallback = renderOptions.SystemFontFallback
            && options.ResourcePolicy.AllowSystemFontEmbedding;
        renderOptions.MathOnlySystemFontFallback = renderOptions.MathOnlySystemFontFallback
            || !options.ResourcePolicy.AllowDocumentFontEmbedding;
        renderOptions.FallbackTextMeasurement = CreateFallbackTextMeasurement(options, measurementOptions);
        renderOptions.FallbackTextFaceMetrics = CreateFallbackTextFaceMetrics(options, measurementOptions);
        if (preserveHtmlResourcePolicy) return new PreparedPdfRequest(request.WithOptions(renderOptions), renderOptions);
        // Retained requests carry prepared callbacks. Restore their package callback
        // before admitting local files under this operation's current host policy.
        if (renderOptions.SynchronousResourceResolver?.Target is LocalFileResourceLoader previousLocal)
            renderOptions.SynchronousResourceResolver = previousLocal.PackageResolver;
        // Prepared requests retain archive callbacks across option snapshots. Recheck
        // current permissions for synchronous reads just as for asynchronous reads below.
        if (!options.ResourcePolicy.AllowEmbeddedPackageResources)
            renderOptions.SynchronousResourceResolver = null;
        HtmlRenderResourceResolver? hostResolver = renderOptions.ResourceResolver;
        if (hostResolver?.Target is LocalFileResourceLoader) hostResolver = null;
        if (hostResolver != null && hostResolver == options.EmbeddedPackageConfiguredResourceResolver) {
            hostResolver = options.EmbeddedPackageHostResourceResolver;
        }
        renderOptions.ResourceResolver = hostResolver;
        if (options.ResourcePolicy.AllowLocalFileAccess && hostResolver == null) {
            // A host that allows local file access expects file: images, stylesheets and fonts next to
            // the document to load, in synchronous and asynchronous saves alike.
            HtmlRenderSynchronousResourceResolver? packageResolver = renderOptions.SynchronousResourceResolver;
            long maximumBytes = renderOptions.MaxResourceBytes;
            renderOptions.SynchronousResourceResolver = new LocalFileResourceLoader(packageResolver, null, maximumBytes).ResolveSynchronously;
        }
        HtmlRenderResourceResolver? embeddedPackageResolver = options.EmbeddedPackageResourceResolver;
        HtmlUrlPolicy hostResourceUrlPolicy = (options.EmbeddedPackageHostResourceUrlPolicy ?? renderOptions.GetResourceUrlPolicy()).Clone();
        ApplyResourceAccessPolicy(
            hostResourceUrlPolicy,
            allowDataUrls: options.ResourcePolicy.AllowDataUris,
            allowFileUrls: options.ResourcePolicy.AllowLocalFileAccess);
        renderOptions.ResourceUrlPolicy = renderOptions.GetResourceUrlPolicy().Clone();
        // Local file access covers the files next to a document loaded from disk, even when the document
        // kept its default (web-only) resource policy. A policy the caller set on the document still wins.
        renderOptions.HostAllowsLocalResourcesUnderBase = options.ResourcePolicy.AllowLocalFileAccess;
        ApplyResourceAccessPolicy(
            renderOptions.ResourceUrlPolicy,
            allowDataUrls: options.ResourcePolicy.AllowDataUris,
            allowFileUrls: options.ResourcePolicy.AllowLocalFileAccess ||
                embeddedPackageResolver != null && options.ResourcePolicy.AllowEmbeddedPackageResources);
        if (embeddedPackageResolver != null || hostResolver != null) {
            renderOptions.ResourceResolver = async (request, cancellationToken) => {
                if (embeddedPackageResolver != null && options.ResourcePolicy.AllowEmbeddedPackageResources) {
                    HtmlResolvedResource? embedded = await embeddedPackageResolver(request, cancellationToken).ConfigureAwait(false);
                    if (embedded != null) return embedded;
                }

                if (hostResolver == null) return null;
                bool hostResourceAllowed = request.Uri.IsFile
                    ? options.ResourcePolicy.AllowLocalFileAccess
                    : options.ResourcePolicy.AllowRemoteResourceResolution;
                hostResourceAllowed = hostResourceAllowed
                    && HtmlUrlPolicyEvaluator.IsAllowed(request.Uri.AbsoluteUri, hostResourceUrlPolicy);
                return hostResourceAllowed
                    ? await hostResolver(request, cancellationToken).ConfigureAwait(false)
                    : null;
            };
        }
        // A configured host resolver owns admission, including a null rejection. Never
        // retry that rejection through the unrestricted built-in local-file loader.
        if (options.ResourcePolicy.AllowLocalFileAccess && hostResolver == null) {
            HtmlRenderResourceResolver? configuredResolver = renderOptions.ResourceResolver;
            long maximumBytes = renderOptions.MaxResourceBytes;
            renderOptions.ResourceResolver = new LocalFileResourceLoader(null, configuredResolver, maximumBytes).ResolveAsync;
        }
        return new PreparedPdfRequest(request.WithOptions(renderOptions), renderOptions);
    }

    private static bool TryReadLocalFileResource(HtmlRenderResourceRequest request, long maximumBytes,
        CancellationToken cancellationToken, out HtmlResolvedResource? resource) {
        cancellationToken.ThrowIfCancellationRequested();
        resource = null;
        if (!request.Uri.IsAbsoluteUri || !request.Uri.IsFile
            || request.Kind is HtmlResourceKind.Script or HtmlResourceKind.Hyperlink) return false;
        string contentType = GetLocalFileContentType(System.IO.Path.GetExtension(request.Uri.LocalPath));
        if (contentType.Length == 0) return false;
        try {
            var file = new System.IO.FileInfo(request.Uri.LocalPath);
            if (!file.Exists || maximumBytes >= 0 && file.Length > maximumBytes) return false;
            resource = new HtmlResolvedResource(System.IO.File.ReadAllBytes(file.FullName), contentType);
            return true;
        } catch (System.IO.IOException) {
            return false;
        } catch (System.UnauthorizedAccessException) {
            return false;
        }
    }

    private static string GetLocalFileContentType(string extension) => extension.ToLowerInvariant() switch {
        ".png" => "image/png",
        ".jpg" or ".jpeg" => "image/jpeg",
        ".gif" => "image/gif",
        ".bmp" => "image/bmp",
        ".webp" => "image/webp",
        ".svg" => "image/svg+xml",
        ".tif" or ".tiff" => "image/tiff",
        ".css" => "text/css",
        ".ttf" => "font/ttf",
        ".otf" => "font/otf",
        ".woff" => "font/woff",
        ".woff2" => "font/woff2",
        _ => string.Empty
    };

    private static HtmlPdfRenderResult ConvertCore(
        HtmlConversionDocument document,
        PreparedPdfRequest prepared,
        HtmlRenderOptions resolved,
        CancellationToken cancellationToken,
        bool paintsWhileSaving = false) {
        PackLongTables(prepared.Request, resolved, paintsWhileSaving);
        HtmlRenderResult rendered = HtmlRenderEngine.ExecuteCore(
            document, prepared.Request, resolved, cancellationToken);
        return CheckAccessibility(
            CreatePdf(rendered.Document, (HtmlPdfExportOptions)resolved, cancellationToken, paintsWhileSaving: paintsWhileSaving).WithRenderResult(rendered),
            (HtmlPdfExportOptions)resolved, cancellationToken);
    }

    private static async Task<HtmlPdfRenderResult> ConvertCoreAsync(
        HtmlConversionDocument document,
        PreparedPdfRequest prepared,
        HtmlRenderOptions resolved,
        CancellationToken cancellationToken,
        bool paintsWhileSaving = false) {
        PackLongTables(prepared.Request, resolved, paintsWhileSaving);
        HtmlRenderResult rendered = await HtmlRenderEngine.ExecuteCoreAsync(
            document, prepared.Request, resolved, cancellationToken).ConfigureAwait(false);
        return CheckAccessibility(
            CreatePdf(rendered.Document, (HtmlPdfExportOptions)resolved, cancellationToken, paintsWhileSaving: paintsWhileSaving).WithRenderResult(rendered),
            (HtmlPdfExportOptions)resolved, cancellationToken);
    }

    // Below this number of rows a table takes little memory, and building its rows again for every reader only costs time.
    private const int PackedTableRowThreshold = 1000;

    /// <summary>Lets layout keep the finished rows of long tables packed when only the file writer reads the pages.</summary>
    private static void PackLongTables(HtmlRenderRequest request, HtmlRenderOptions resolved, bool paintsWhileSaving) {
        if (PaintsWhileSaving((HtmlPdfExportOptions)resolved, paintsWhileSaving) && request.PageSet.Mode != HtmlRenderPageSetMode.Stitched)
            resolved.PackedTableRowThreshold ??= PackedTableRowThreshold;
        else resolved.PackedTableRowThreshold = null;
    }

    // A page painted while saving can be laid out only once. A strict conversion and the accessibility check serialize
    // the model before it is saved, and headers and footers that show the number of pages take another layout pass.
    private static bool PaintsWhileSaving(HtmlPdfExportOptions options, bool requested) => requested
        && options.LossPolicy != OfficeLossPolicy.Fail && !options.CheckAccessibility && !options.PdfOptions.HasAnyRunningContent;

    // Opt-in: errors become failure diagnostics, so LossPolicy.Fail refuses an inaccessible PDF; warnings record no loss.
    private static HtmlPdfRenderResult CheckAccessibility(HtmlPdfRenderResult rendered, HtmlPdfExportOptions options,
        CancellationToken cancellationToken) {
        if (!options.CheckAccessibility) return rendered;
        HtmlPdfAccessibilityValidationResult validation = HtmlPdfAccessibilityValidator.Validate(rendered, cancellationToken);
        foreach (HtmlPdfAccessibilityIssue issue in validation.Issues) {
            rendered.ConversionReport.Add(new PdfCore.PdfConversionWarning(
                "Html", issue.Code, "html-accessibility", issue.Message, issue.Severity, OfficeConversionLossKind.None));
        }
        return rendered;
    }

    private static void CopyAdapterOptions(HtmlPdfExportOptions source, HtmlPdfExportOptions target) {
        target.LibrarySelectedDefaultFontFamily = source.LibrarySelectedDefaultFontFamily;
        target.InteractiveFormControls = source.InteractiveFormControls;
        target.MathMlSourceModificationDate = source.MathMlSourceModificationDate;
        target.PrintLayoutWidthCssPixels = source.PrintLayoutWidthCssPixels;
        target.AutoFitWidePrintContent = source.AutoFitWidePrintContent;
        target.MaxOutlinedTextCharactersPerRun = source.MaxOutlinedTextCharactersPerRun;
        target.MaxOutlinedTextPathCommands = source.MaxOutlinedTextPathCommands;
        target.PdfOptions = source.PdfOptions.Clone();
        target.TextShapingProvider = source.TextShapingProvider;
        target.EmbeddedPackageResourceResolver = source.EmbeddedPackageResourceResolver;
        target.EmbeddedPackageHostResourceUrlPolicy = source.EmbeddedPackageHostResourceUrlPolicy?.Clone();
        target.EmbeddedPackageConfiguredResourceResolver = source.EmbeddedPackageConfiguredResourceResolver;
        target.EmbeddedPackageHostResourceResolver = source.EmbeddedPackageHostResourceResolver;
    }

    private readonly struct PreparedPdfRequest {
        internal PreparedPdfRequest(HtmlRenderRequest request, HtmlPdfExportOptions options) {
            Request = request;
            Options = options;
        }
        internal HtmlRenderRequest Request { get; }
        internal HtmlPdfExportOptions Options { get; }
    }

    private static void ApplyResourceAccessPolicy(HtmlUrlPolicy policy, bool allowDataUrls, bool allowFileUrls) {
        policy.AllowDataUrls = allowDataUrls;
        policy.DisallowFileUrls = !allowFileUrls;
        SetAllowedScheme(policy, "data", allowDataUrls);
        SetAllowedScheme(policy, Uri.UriSchemeFile, allowFileUrls);
    }

    private static void SetAllowedScheme(HtmlUrlPolicy policy, string scheme, bool allowed) {
        if (allowed) {
            policy.AllowedUrlSchemes.Add(scheme);
        } else {
            policy.AllowedUrlSchemes.Remove(scheme);
        }
    }

    internal static HtmlPdfRenderResult CreatePdf(HtmlRenderDocument rendered, HtmlPdfExportOptions options, CancellationToken cancellationToken,
        IReadOnlyList<HtmlPdfOutlineTarget>? documentOutline = null, PdfImageResourceCache? sharedImages = null, int? sectionOrder = null, bool paintsWhileSaving = false) {
        cancellationToken.ThrowIfCancellationRequested();
        HtmlDiagnosticReport diagnostics = rendered.DiagnosticReport.Clone();

        var conversionReport = new PdfCore.PdfConversionReport();
        string? structurePrefix = sectionOrder == null ? null : "section-" + sectionOrder.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":";
        PdfCore.PdfCreateOptions documentOptions = PdfCore.PdfCreateOptions.CreateConversionSnapshot(options.PdfOptions);
        // The HTML renderer replaces uncovered text itself and keeps the source text for extraction.
        documentOptions.SubstituteUncoveredText = false;
        documentOptions.ReportsMissingFontFeatures = false;
        documentOptions.MaxGeneratedOutputBytes = options.PdfOutputByteLimit;
        documentOptions.TextShapingLanguageOverride = options.TextShapingLanguage;
        documentOptions.UseContentStreamCompressionByDefault();
        documentOptions.UseCompactFileFormByDefault();
        // Layout and paint use the same library-selected compatibility faces. Source-selected
        // host fonts remain subject to the separate document-font permission below.
        ApplyLibraryDefaultFontEmbedding(options, documentOptions);
        PdfCore.PdfDocument pdf = PdfCore.PdfDocument.CreateForImportedLayout(documentOptions);
        var mathMlFiles = new HtmlPdfMathMlFiles(options.MathMlSourceModificationDate);
        pdf.Options.ReportDiagnosticsTo(conversionReport, "OfficeIMO.Html.Pdf");
        if (rendered.Metadata.Title != null
            || rendered.Metadata.Author != null
            || rendered.Metadata.Subject != null
            || rendered.Metadata.Keywords != null) {
            // Values set on PdfOptions.Metadata already seeded the document and replace the HTML document's own.
            PdfCore.PdfDocumentProperties configured = documentOptions.Properties;
            pdf.UpdateProperties(new PdfCore.PdfDocumentProperties {
                Title = configured.Title == null ? rendered.Metadata.Title : null,
                Author = configured.Author == null ? rendered.Metadata.Author : null,
                Subject = configured.Subject == null ? rendered.Metadata.Subject : null,
                Keywords = configured.Keywords == null ? rendered.Metadata.Keywords : null
            });
        }
        if ((string.IsNullOrWhiteSpace(documentOptions.Language)
             || string.Equals(documentOptions.Language, "und", StringComparison.OrdinalIgnoreCase))
            && rendered.Metadata.Language != null) {
            pdf.Language(rendered.Metadata.Language);
        }
        if (rendered.Metadata.Title != null || rendered.Metadata.Direction == HtmlRenderTextDirection.RightToLeft) {
            pdf.ViewerPreferences(preferences => {
                if (rendered.Metadata.Title != null) preferences.DisplayDocTitle = true;
                if (rendered.Metadata.Direction == HtmlRenderTextDirection.RightToLeft) preferences.Direction = PdfCore.PdfViewerDirection.RightToLeft;
            });
        }
        PdfCore.PdfEmbeddedFontFamily? configuredFontFamily = options.ConfiguredFontFamily;
        if (configuredFontFamily is { } fontFamily) {
            pdf.UseFontFamily(fontFamily);
            RegisterExplicitCssFontFamily(pdf.Options, fontFamily);
        }

        PdfImageResourceCache imageResources = sharedImages ?? new PdfImageResourceCache(options);
        imageResources.BeginSection(conversionReport, cancellationToken);
        var linkTargets = new LinkTargets(rendered, documentOptions, conversionReport, cancellationToken,
            allowDeferredDestinations: options.ResolveSectionLink != null);
        var reservedFontSlots = new HashSet<PdfCore.PdfStandardFont>();
        if (configuredFontFamily != null) reservedFontSlots.Add(PdfCore.PdfStandardFont.Helvetica);
        RegisteredWebFonts webFonts = RegisterWebFonts(
            pdf.Options,
            rendered,
            diagnostics,
            options.MaxOutlinedTextCharactersPerRun,
            options.MaxOutlinedTextPathCommands,
            options.TextShapingProvider,
            options.TextShapingLanguage,
            cancellationToken);
        webFonts.LossPolicy = options.LossPolicy;
        webFonts.AllowInstalledFontFaces = options.ResourcePolicy.AllowSystemFontEmbedding
            && options.ResourcePolicy.AllowDocumentFontEmbedding;
        var activeWebFontFamilies = new HashSet<string>(
            webFonts.Slots.Keys,
            StringComparer.OrdinalIgnoreCase);
        PdfCore.PdfTextFallbackFeatures activeTextFallbacks = ResolveTextFallbackFeatures(rendered, options.TextFallbacks);
        if (options.ResourcePolicy.AllowSystemFontEmbedding) {
            if (options.ResourcePolicy.AllowDocumentFontEmbedding) {
                RegisterUsedSystemFontFamilies(pdf.Options, rendered, activeWebFontFamilies,
                    reservedFontSlots, cancellationToken);
            } else if ((activeTextFallbacks != PdfCore.PdfTextFallbackFeatures.None
                    || options.LibrarySelectedDefaultFontFamily != null) && configuredFontFamily == null) {
                RegisterLibrarySelectedDefaultSystemFontFamily(
                    pdf.Options,
                    rendered,
                    activeWebFontFamilies,
                    reservedFontSlots,
                    options.LibrarySelectedDefaultFontFamily,
                    cancellationToken);
            }
        }
        ReserveUsedStandardFontSlots(rendered, activeWebFontFamilies, reservedFontSlots);
        foreach (PdfCore.PdfStandardFont slot in webFonts.Slots.Values) {
            reservedFontSlots.Add(PdfCore.PdfStandardFontMapper.GetFontFamily(slot));
        }
        if (activeTextFallbacks != PdfCore.PdfTextFallbackFeatures.None) {
            // Selecting an installed run fallback reads the whole font. When every run's own
            // faces hold a glyph for each of its characters, the writer never consults a run
            // fallback, so only document-font selection remains.
            string requiredText = CollectRenderedTextForFontFallbackSelection(rendered, webFonts, cancellationToken, out bool runFallbackReachable);
            if (!runFallbackReachable) {
                activeTextFallbacks &= ~(PdfCore.PdfTextFallbackFeatures.MultilingualFonts
                    | PdfCore.PdfTextFallbackFeatures.SymbolAndEmojiFonts);
            }
            pdf.Options.UseTextFallbacks(
                activeTextFallbacks,
                reservedFontSlots,
                options.ResourcePolicy.AllowSystemFontEmbedding,
                preserveConfiguredFontSlots: configuredFontFamily != null,
                requiredText: requiredText);
        }
        pdf.UseTextShaping(options.TextShapingMode, options.TextShapingProvider);
        var headingDocumentOrder = rendered.Headings
            .Select((heading, index) => new { Heading = heading, Index = index })
            .ToDictionary(item => item.Heading, item => item.Index);
        ILookup<int, HtmlRenderHeading> headingsByPage = rendered.Headings.ToLookup(heading => heading.PageNumber);
        ILookup<int, HtmlPdfPageOutline>? documentOutlinesByPage = documentOutline == null ? null
            : ResolveDocumentOutlines(rendered, documentOutline, options.NamedDestinationPrefix, diagnostics, cancellationToken);
        double printLayoutScale = ResolvePrintLayoutScale(options);
        paintsWhileSaving = PaintsWhileSaving(options, paintsWhileSaving);
        foreach (HtmlRenderPage renderedPage in rendered.Pages) {
            cancellationToken.ThrowIfCancellationRequested();
            double pageWidth = renderedPage.Width * PointsPerCssPixel * printLayoutScale;
            double pageHeight = renderedPage.Height * PointsPerCssPixel * printLayoutScale;
            pdf.Page(page => {
                PdfCore.PdfCreateOptions pageOptions = pdf.CompositionOptions;
                page.Size(global::OfficeIMO.OfficeLength.Points(pageWidth), global::OfficeIMO.OfficeLength.Points(pageHeight))
                    .Margin(global::OfficeIMO.OfficeLength.Points(0D));
                if (renderedPage.PrintProduction != null) {
                    double trimInset = renderedPage.PrintProduction.TrimInset * PointsPerCssPixel * printLayoutScale;
                    double bleedInset = renderedPage.PrintProduction.BleedInset * PointsPerCssPixel * printLayoutScale;
                    page.PrintProductionPageBoxes(new PdfCore.PdfPrintProductionPageBoxes(
                        global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(trimInset)),
                        global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(bleedInset))));
                }
                void PaintPage(PdfCore.PdfPageCanvas canvas) {
                    webFonts.PageOptions = pageOptions;
                    // The retained HTML surface already clips its paint at the page edge.
                    // Keep that source boundary outside print and element transforms.
                    void Paint(PdfCore.PdfPageCanvas target) {
                        target.SourceClip(0D, 0D, pageWidth, pageHeight, sourcePaint => {
                            if (printLayoutScale == 1D) {
                                AddPageVisuals(sourcePaint, renderedPage, webFonts, imageResources, conversionReport, options.InteractiveFormControls, cancellationToken, mathMlFiles, linkTargets, structurePrefix);
                            } else {
                                sourcePaint.Effect(OfficeTransform.Scale(printLayoutScale, printLayoutScale), 1D,
                                    content => AddPageVisuals(content, renderedPage, webFonts, imageResources, conversionReport, options.InteractiveFormControls, cancellationToken, mathMlFiles, linkTargets, structurePrefix));
                            }
                        });
                        if (documentOutlinesByPage != null) {
                            foreach (HtmlPdfPageOutline entry in documentOutlinesByPage[renderedPage.PageNumber])
                                target.Outline(entry.Target.Title, entry.Target.Level, Math.Max(0D, entry.Y * PointsPerCssPixel * printLayoutScale),
                                    PdfCore.PdfOutlineState.Default, entry.Target.Order);
                        }
                    }
                    if (structurePrefix == null || documentOptions.TaggedStructureMode != PdfCore.PdfTaggedStructureMode.CatalogMarkers) Paint(canvas);
                    else {
                        var sectionCanvas = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
                        Paint(sectionCanvas);
                        if (HasCanvasContent(sectionCanvas.Items))
                            canvas.Structure(PdfCore.PdfCanvasStructureRole.Section, nested => nested.AddItems(sectionCanvas.Items),
                                new PdfCore.PdfCanvasStructureOptions { StructureElementKey = structurePrefix, LogicalOrder = sectionOrder });
                        else canvas.AddItems(sectionCanvas.Items);
                    }
                    if (documentOutlinesByPage == null)
                        AddPageOutlines(canvas, headingsByPage[renderedPage.PageNumber], headingDocumentOrder, printLayoutScale, cancellationToken);
                }
                if (!paintsWhileSaving) {
                    page.Canvas(PaintPage);
                    return;
                }
                // Painting reports each finding once, so only a page without findings paints the same again.
                int findings = conversionReport.Warnings.Count + diagnostics.Count;
                page.RepeatableCanvas(PaintPage, () => conversionReport.Warnings.Count + diagnostics.Count == findings,
                    renderedPage.ReleaseScene, cancellationToken);
            });
        }

        IReadOnlyList<PdfCore.PdfTextEncodingDiagnostic> encodingDiagnostics = pdf.AnalyzeTextEncodingForNextOutput(cancellationToken);
        if (encodingDiagnostics.Count > 0) {
            throw new HtmlConversionException(diagnostics.Concat(encodingDiagnostics.Select(
                diagnostic => new HtmlDiagnostic(
                    "OfficeIMO.Html.Pdf",
                    diagnostic.Code,
                    diagnostic.Message,
                    OfficeDiagnosticSeverity.Error,
                    diagnostic.Source,
                    detail: diagnostic.Location))));
        }

        if (options.LossPolicy == OfficeLossPolicy.Fail
            && diagnostics.Any(static diagnostic =>
                diagnostic.LossKind != OfficeConversionLossKind.None
                || diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                || diagnostic.Severity == OfficeDiagnosticSeverity.Error)) {
            throw new HtmlConversionException(diagnostics);
        }
        if (options.LossPolicy == OfficeLossPolicy.Fail && sectionOrder == null) {
            // Font providers can decline only when the PDF writer paints a run.
            // Qualify that stage before returning a strict model or image scene,
            // as well as before exposing bytes through the direct PDF routes.
            _ = pdf.SerializeBytes(cancellationToken);
        }
        if (options.LossPolicy == OfficeLossPolicy.Fail && conversionReport.HasLoss) {
            throw new HtmlConversionException(diagnostics.Concat(conversionReport.Warnings
                .Where(static warning => warning.LossKind != OfficeConversionLossKind.None)
                .Select(static warning => new HtmlDiagnostic(
                    warning.Converter,
                    warning.Code,
                    warning.Message,
                    warning.Severity == OfficeDiagnosticSeverity.Error
                        ? OfficeDiagnosticSeverity.Error : OfficeDiagnosticSeverity.Warning,
                    warning.Source,
                    lossKind: warning.LossKind))));
        }

        cancellationToken.ThrowIfCancellationRequested();
        return new HtmlPdfRenderResult(pdf, diagnostics, conversionReport);
    }

    private static void AddPageOutlines(PdfCore.PdfPageCanvas canvas, IEnumerable<HtmlRenderHeading> headings, IReadOnlyDictionary<HtmlRenderHeading, int> headingDocumentOrder, double pageScale, CancellationToken cancellationToken) {
        foreach (HtmlRenderHeading heading in headings) {
            cancellationToken.ThrowIfCancellationRequested();
            canvas.Outline(heading.Text, heading.Level, Math.Max(0D, heading.Y * PointsPerCssPixel * pageScale), heading.BookmarkState switch {
                HtmlRenderBookmarkState.Open => PdfCore.PdfOutlineState.Open,
                HtmlRenderBookmarkState.Closed => PdfCore.PdfOutlineState.Closed,
                _ => PdfCore.PdfOutlineState.Default
            }, headingDocumentOrder[heading], "html-element:" + heading.SemanticNodeId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
    }

    private static void AddPageVisuals(PdfCore.PdfPageCanvas canvas, HtmlRenderPage page, RegisteredWebFonts webFonts, PdfImageResourceCache imageResources, PdfCore.PdfConversionReport conversionReport, bool interactiveFormControls, CancellationToken cancellationToken, HtmlPdfMathMlFiles mathMlFiles, LinkTargets linkTargets, string? structurePrefix) {
        page.HoldPackedRows(true);
        try {
            HtmlPdfPagePaintContext pagePaint = HtmlPdfPagePaintContext.Create(page, mathMlFiles, linkTargets, structurePrefix);
            foreach (HtmlRenderVisual visual in InPaintOrder(page.Scene)) {
                cancellationToken.ThrowIfCancellationRequested();
                AddVisual(canvas, visual, webFonts, imageResources, conversionReport, page.Width, page.Height, interactiveFormControls, cancellationToken, pagePaint: pagePaint);
            }
        } finally {
            page.HoldPackedRows(false);
        }
    }

    /// <summary>Returns visuals in stable paint order; most lists are already ordered and are not copied.</summary>
    private static IEnumerable<HtmlRenderVisual> InPaintOrder(IReadOnlyList<HtmlRenderVisual> visuals) {
        for (int index = 1; index < visuals.Count; index++) {
            if (visuals[index].PaintOrder < visuals[index - 1].PaintOrder) return visuals.OrderBy(item => item.PaintOrder);
        }
        return visuals;
    }

    private static void AddVisual(
        PdfCore.PdfPageCanvas canvas,
        HtmlRenderVisual visual,
        RegisteredWebFonts webFonts, PdfImageResourceCache imageResources,
        PdfCore.PdfConversionReport conversionReport,
        double surfaceWidth,
        double surfaceHeight,
        bool interactiveFormControls,
        CancellationToken cancellationToken,
        bool textAsSpan = false,
        ClipBounds? activeClip = null,
        bool logicalTextOwned = false,
        HtmlPdfPagePaintContext? pagePaint = null) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!activeClip.HasValue && !IsVisualContainer(visual) && ExceedsSurface(visual, surfaceWidth, surfaceHeight)) {
            double right = visual.X + visual.Width;
            double bottom = visual.Y + visual.Height;
            if (right <= 0D || bottom <= 0D || visual.X >= surfaceWidth || visual.Y >= surfaceHeight) return;
            AddPageClippedVisual(canvas, visual, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight,
                interactiveFormControls, cancellationToken, textAsSpan, logicalTextOwned, pagePaint);
            return;
        }
        if (!textAsSpan && !logicalTextOwned && visual.SemanticSourceOrder.HasValue
            && (visual is HtmlRenderText { IsPaintOnly: false } || visual is HtmlRenderLogicalTextGroup)) {
            var anonymousContent = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            AddVisual(anonymousContent, visual, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight,
                interactiveFormControls, cancellationToken, textAsSpan: true, activeClip, logicalTextOwned, pagePaint);
            if (HasCanvasContent(anonymousContent.Items))
                canvas.AddStructure(PdfCore.PdfCanvasStructureRole.Paragraph, anonymousContent,
                    new PdfCore.PdfCanvasStructureOptions { LogicalOrder = visual.SemanticSourceOrder, IsAnonymousBlock = true });
            else canvas.AddItems(anonymousContent.Items);
            return;
        }
        if (visual is HtmlRenderFormField formField) {
            bool fullyContained = !activeClip.HasValue || activeClip.Value.AllowsInteractiveWidgets && activeClip.Value.Contains(formField);
            AddFormField(canvas, formField, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls && fullyContained, cancellationToken, textAsSpan, activeClip, logicalTextOwned, pagePaint);
        } else if (visual is HtmlRenderAnchorFragment anchorFragment) {
            if (pagePaint?.IsActive(anchorFragment) == true) AddAnchorFragment(canvas, anchorFragment);
        } else if (visual is HtmlRenderShape shape) {
            AddShape(canvas, shape, imageResources, conversionReport, cancellationToken, pagePaint?.SuppressesLink(shape) == true);
        } else if (visual is HtmlRenderText text) {
            AddText(canvas, text, webFonts, conversionReport, surfaceWidth, textAsSpan, logicalTextOwned, cancellationToken,
                suppressLink: pagePaint?.SuppressesLink(text) == true,
                constrainToSurface: !activeClip.HasValue || activeClip.Value.ConstrainToSurface,
                logicalClip: activeClip ?? new ClipBounds(0D, 0D, surfaceWidth, surfaceHeight));
        } else if (visual is HtmlRenderNamedDestination destination) {
            canvas.NamedDestination(
                MapNamedDestination(destination.Name),
                global::OfficeIMO.OfficeLength.Points(destination.X * PointsPerCssPixel),
                global::OfficeIMO.OfficeLength.Points(destination.Y * PointsPerCssPixel));
        } else if (visual is HtmlRenderImage image) {
            try {
                if (!AddImage(canvas, image, imageResources, pagePaint?.SuppressesLink(image) == true)) {
                    ReportImagePayloadOmitted(conversionReport, image,
                        "The image payload could not be prepared as a PDF raster resource.");
                }
            } catch (System.NotSupportedException exception) {
                ReportImagePayloadOmitted(conversionReport, image, exception.Message);
            }
        } else if (visual is HtmlRenderDrawing drawing) {
            AddDrawing(canvas, drawing, webFonts, imageResources, conversionReport, cancellationToken,
                pagePaint?.SuppressesLink(drawing) == true, pagePaint?.LinkTargets);
        } else if (visual is HtmlRenderImagePattern imagePattern) {
            AddImagePattern(canvas, imagePattern, imageResources, cancellationToken);
        } else if (visual is HtmlRenderClipGroup group) {
            AddClipGroup(canvas, group, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, activeClip, logicalTextOwned, pagePaint);
        } else if (visual is HtmlRenderPathClipGroup pathClipGroup) {
            AddPathClipGroup(canvas, pathClipGroup, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, activeClip, logicalTextOwned, pagePaint);
        } else if (visual is HtmlRenderEffectGroup effectGroup) {
            AddEffectGroup(canvas, effectGroup, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, activeClip, logicalTextOwned, pagePaint);
        } else if (visual is HtmlRenderLayoutRegion layoutRegion) {
            foreach (HtmlRenderVisual child in InPaintOrder(layoutRegion.Visuals)) {
                AddVisual(canvas, child, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, activeClip, logicalTextOwned, pagePaint);
            }
        } else if (visual is HtmlRenderSemanticGroup semanticGroup) {
            AddSemanticGroup(canvas, semanticGroup, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, activeClip, logicalTextOwned, pagePaint);
        } else if (visual is HtmlRenderLogicalTextGroup logicalTextGroup) {
            AddLogicalTextGroup(canvas, logicalTextGroup, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, activeClip, logicalTextOwned, pagePaint);
        }
    }

    private static bool ExceedsSurface(HtmlRenderVisual visual, double surfaceWidth, double surfaceHeight) =>
        visual.X < -0.001D || visual.Y < -0.001D
        || visual.X + visual.Width > surfaceWidth + 0.001D
        || visual.Y + visual.Height > surfaceHeight + 0.001D;

    private static bool IsVisualContainer(HtmlRenderVisual visual) =>
        visual is HtmlRenderClipGroup
        or HtmlRenderPathClipGroup
        or HtmlRenderEffectGroup
        or HtmlRenderSemanticGroup
        or HtmlRenderLogicalTextGroup
        or HtmlRenderLayoutRegion;

    private static void AddFormField(PdfCore.PdfPageCanvas canvas, HtmlRenderFormField field, RegisteredWebFonts webFonts, PdfImageResourceCache imageResources, PdfCore.PdfConversionReport conversionReport, double surfaceWidth, double surfaceHeight, bool interactiveFormControls, CancellationToken cancellationToken, bool textAsSpan, ClipBounds? activeClip, bool logicalTextOwned, HtmlPdfPagePaintContext? pagePaint) {
        bool hasInvalidPdfButtonValue = (field.FieldKind == HtmlRenderFormFieldKind.CheckBox || field.FieldKind == HtmlRenderFormFieldKind.RadioButton)
            && (string.IsNullOrWhiteSpace(field.Value) || string.IsNullOrWhiteSpace(field.RadioOption));
        if (!interactiveFormControls
            || string.IsNullOrWhiteSpace(field.Name)
            || hasInvalidPdfButtonValue
            || field.FieldKind == HtmlRenderFormFieldKind.Choice && field.Options.Count == 0) {
            foreach (HtmlRenderVisual child in InPaintOrder(field.Visuals)) {
                AddVisual(canvas, child, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, activeClip, logicalTextOwned, pagePaint);
            }
            return;
        }

        var style = new PdfCore.PdfFormFieldStyle {
            LogicalOrder = field.SemanticSourceOrder,
            BackgroundColor = field.BackgroundColor.HasValue ? (field.BackgroundColor.Value.A == 0 ? (global::OfficeIMO.OfficeColor?)null : field.BackgroundColor.Value) : null,
            BorderColor = field.BorderColor.HasValue ? (field.BorderColor.Value.A == 0 ? (global::OfficeIMO.OfficeColor?)null : field.BorderColor.Value) : null,
            BorderWidth = global::OfficeIMO.OfficeLength.Points(field.BorderWidth * PointsPerCssPixel),
            BorderStyle = field.BorderStyle == "dashed" ? PdfCore.PdfBorderStyle.Dashed : PdfCore.PdfBorderStyle.Solid,
            CornerRadius = global::OfficeIMO.OfficeLength.Points(field.CornerRadius * PointsPerCssPixel),
            TextColor = (field.TextColor.A == 0 ? (global::OfficeIMO.OfficeColor?)null : field.TextColor) ?? global::OfficeIMO.OfficeColor.Black,
            MarkColor = (field.TextColor.A == 0 ? (global::OfficeIMO.OfficeColor?)null : field.TextColor) ?? global::OfficeIMO.OfficeColor.Black,
            IsReadOnly = field.IsReadOnly,
            IsNoExport = field.IsDisabled || field.MappingName.Length == 0,
            IsRequired = field.IsRequired,
            IsMultiline = field.IsMultiline,
            IsPassword = field.IsPassword,
            IsFileSelect = field.IsFileSelect,
            MaxLength = field.MaximumLength,
            AlternateName = field.AlternateName,
            MappingName = field.MappingName.Length == 0 ? null : field.MappingName,
            TextAlignment = MapFormFieldTextAlignment(field.TextAlignment, field.FieldKind)
        };
        double x = field.X * PointsPerCssPixel;
        double y = field.Y * PointsPerCssPixel;
        double width = field.Width * PointsPerCssPixel;
        double height = field.Height * PointsPerCssPixel;
        double fontSize = Math.Max(1D, field.Font.Size * PointsPerCssPixel);
        if (field.FieldKind == HtmlRenderFormFieldKind.Text) {
            if (field.IsPassword && field.Value.Length > 0) {
                string maskedValue = new('*', field.Value.Length);
                canvas.TextFieldWithInitialAppearance(field.Name, string.Empty, maskedValue, x, y, width, height, fontSize, style, style);
            } else if (field.Value.Length == 0 && field.Placeholder.Length > 0) {
                PdfCore.PdfFormFieldStyle appearanceStyle = style.Clone();
                appearanceStyle.TextColor = (field.PlaceholderTextColor.A == 0 ? (global::OfficeIMO.OfficeColor?)null : field.PlaceholderTextColor) ?? global::OfficeIMO.OfficeColor.Black;
                canvas.TextFieldWithInitialAppearance(field.Name, field.Value, field.Placeholder, x, y, width, height, fontSize, style, appearanceStyle);
            } else {
                canvas.TextField(field.Name, field.Value, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), global::OfficeIMO.OfficeLength.Points(fontSize), style);
            }
            if (!field.IsPassword && !string.IsNullOrWhiteSpace(field.Value)) {
                canvas.SearchableText(field.Value, x, y + Math.Min(height, fontSize), logicalOrder: field.SemanticSourceOrder);
            }
        } else if (field.FieldKind == HtmlRenderFormFieldKind.CheckBox) {
            canvas.CheckBox(field.Name, field.IsSelected, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), field.RadioOption ?? "Yes", style: style, exportValue: field.Value);
        } else if (field.FieldKind == HtmlRenderFormFieldKind.Choice) {
            IReadOnlyList<PdfCore.PdfFormFieldOption> choiceOptions = field.Options
                .Select((label, index) => new PdfCore.PdfFormFieldOption(
                    index < field.OptionValues.Count ? field.OptionValues[index] : label,
                    label))
                .ToList();
            IReadOnlyList<string>? selectedValues = !field.AllowsMultipleSelection && field.Values.Count == 0 ? null : field.Values;
            IReadOnlyList<int> selectedIndices = field.IsComboBox ? Array.Empty<int>() : field.SelectedOptionIndices;
            canvas.ChoiceFieldWithSelectedIndices(field.Name, choiceOptions, selectedValues, selectedIndices, x, y, width, height, fontSize, field.IsComboBox, field.AllowsMultipleSelection, style);
            IEnumerable<string> searchableLabels = selectedIndices.Count > 0
                ? selectedIndices.Where(index => index >= 0 && index < choiceOptions.Count).Select(index => choiceOptions[index].DisplayText)
                : field.Values.Select(value => choiceOptions.FirstOrDefault(option => string.Equals(option.ExportValue, value, StringComparison.Ordinal))?.DisplayText ?? value);
            string searchableValue = string.Join(" ", searchableLabels
                .Where(value => !string.IsNullOrWhiteSpace(value)));
            if (searchableValue.Length > 0) {
                canvas.SearchableText(searchableValue, x, y + Math.Min(height, fontSize), logicalOrder: field.SemanticSourceOrder);
            }
        } else {
            canvas.RadioButtonWithExportValue(field.Name, field.RadioOption!, field.Value, field.IsSelected, x, y, width, height, style);
        }
    }

    private static PdfCore.PdfFormFieldTextAlignment? MapFormFieldTextAlignment(OfficeAlignment alignment, HtmlRenderFormFieldKind fieldKind) =>
        fieldKind == HtmlRenderFormFieldKind.CheckBox || fieldKind == HtmlRenderFormFieldKind.RadioButton
            ? null
            : alignment == OfficeAlignment.Center
                ? PdfCore.PdfFormFieldTextAlignment.Center
                : alignment == OfficeAlignment.Right
                    ? PdfCore.PdfFormFieldTextAlignment.Right
                    : PdfCore.PdfFormFieldTextAlignment.Left;

    private static bool IntersectsSurface(HtmlRenderVisual visual, double surfaceWidth, double surfaceHeight) =>
        visual.X + visual.Width > 0D && visual.Y + visual.Height > 0D
        && visual.X < surfaceWidth && visual.Y < surfaceHeight;

    private static bool IsTextContentGroup(HtmlRenderSemanticGroupRole role) =>
        HtmlRenderSemanticGroup.IsTextContentRole(role);

    private static PdfCore.PdfCanvasTableHeaderScope? MapTableHeaderScope(HtmlRenderTableHeaderScope? scope) {
        if (scope == HtmlRenderTableHeaderScope.Row) return PdfCore.PdfCanvasTableHeaderScope.Row;
        if (scope == HtmlRenderTableHeaderScope.Column) return PdfCore.PdfCanvasTableHeaderScope.Column;
        if (scope == HtmlRenderTableHeaderScope.Both) return PdfCore.PdfCanvasTableHeaderScope.Both;
        return null;
    }

    private static void AddEffectGroup(
        PdfCore.PdfPageCanvas canvas,
        HtmlRenderEffectGroup group,
        RegisteredWebFonts webFonts, PdfImageResourceCache imageResources,
        PdfCore.PdfConversionReport conversionReport,
        double surfaceWidth,
        double surfaceHeight,
        bool interactiveFormControls,
        CancellationToken cancellationToken,
        bool textAsSpan,
        ClipBounds? activeClip,
        bool logicalTextOwned,
        HtmlPdfPagePaintContext? pagePaint) {
        OfficeTransform transform = group.Transform;
        var scaled = new OfficeTransform(
            transform.M11,
            transform.M12,
            transform.M21,
            transform.M22,
            transform.OffsetX * PointsPerCssPixel,
            transform.OffsetY * PointsPerCssPixel);
        ClipBounds currentWindow = activeClip.HasValue && !activeClip.Value.ConstrainToSurface
            ? activeClip.Value
            : ClipBounds.Intersect(activeClip, new ClipBounds(0D, 0D, surfaceWidth, surfaceHeight));
        ClipBounds logicalWindow = currentWindow.InEffectCoordinateSpace(transform);
        if (group.Effects is { CompositesAsGroup: true } effects) {
            canvas.CompositedGroup(scaled, group.Opacity, effects.BlendMode, nested => AddChildren(nested, group.Visuals),
                effects.Mask == null ? null : mask => AddChildren(mask, effects.Mask));
        } else {
            canvas.Effect(scaled, group.Opacity, nested => AddChildren(nested, group.Visuals));
        }

        void AddChildren(PdfCore.PdfPageCanvas nested, IReadOnlyList<HtmlRenderVisual> visuals) {
            foreach (HtmlRenderVisual child in InPaintOrder(visuals)) {
                cancellationToken.ThrowIfCancellationRequested();
                AddVisual(nested, child, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, logicalWindow, logicalTextOwned, pagePaint);
            }
        }
    }

    private static void AddClipGroup(
        PdfCore.PdfPageCanvas canvas,
        HtmlRenderClipGroup group,
        RegisteredWebFonts webFonts, PdfImageResourceCache imageResources,
        PdfCore.PdfConversionReport conversionReport,
        double surfaceWidth,
        double surfaceHeight,
        bool interactiveFormControls,
        CancellationToken cancellationToken,
        bool textAsSpan,
        ClipBounds? activeClip,
        bool logicalTextOwned,
        HtmlPdfPagePaintContext? pagePaint) {
        bool constrainToSurface = !activeClip.HasValue || activeClip.Value.ConstrainToSurface;
        double left = group.ClipHorizontal ? (constrainToSurface ? Math.Max(0D, group.ClipX) : group.ClipX) : (constrainToSurface ? 0D : group.X);
        double top = group.ClipVertical ? (constrainToSurface ? Math.Max(0D, group.ClipY) : group.ClipY) : (constrainToSurface ? 0D : group.Y);
        double right = group.ClipHorizontal ? (constrainToSurface ? Math.Min(surfaceWidth, group.ClipX + group.ClipWidth) : group.ClipX + group.ClipWidth) : (constrainToSurface ? surfaceWidth : group.X + group.Width);
        double bottom = group.ClipVertical ? (constrainToSurface ? Math.Min(surfaceHeight, group.ClipY + group.ClipHeight) : group.ClipY + group.ClipHeight) : (constrainToSurface ? surfaceHeight : group.Y + group.Height);
        if (right <= left + 0.0001D || bottom <= top + 0.0001D) {
            // A paint clip does not remove the source's navigation targets.
            AddClippedNamedDestinations(canvas, group.Visuals, OfficeTransform.Identity, cancellationToken);
            return;
        }
        ClipBounds clip = ClipBounds.Intersect(activeClip, new ClipBounds(left, top, right, bottom, constrainToSurface: constrainToSurface));
        canvas.SourceClip(
            left * PointsPerCssPixel,
            top * PointsPerCssPixel,
            (right - left) * PointsPerCssPixel,
            (bottom - top) * PointsPerCssPixel,
            clipped => {
                foreach (HtmlRenderVisual child in InPaintOrder(group.Visuals)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    AddVisual(clipped, child, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, clip, logicalTextOwned, pagePaint);
                }
            });
    }

    private static void AddPathClipGroup(
        PdfCore.PdfPageCanvas canvas,
        HtmlRenderPathClipGroup group,
        RegisteredWebFonts webFonts, PdfImageResourceCache imageResources,
        PdfCore.PdfConversionReport conversionReport,
        double surfaceWidth,
        double surfaceHeight,
        bool interactiveFormControls,
        CancellationToken cancellationToken,
        bool textAsSpan,
        ClipBounds? activeClip,
        bool logicalTextOwned,
        HtmlPdfPagePaintContext? pagePaint) {
        ClipBounds clip = ClipBounds.Intersect(activeClip, new ClipBounds(
            group.X,
            group.Y,
            group.X + group.Width,
            group.Y + group.Height,
            allowsInteractiveWidgets: false));
        double clipX = group.ClipX * PointsPerCssPixel;
        double clipY = group.ClipY * PointsPerCssPixel;
        OfficeClipPath clipPath = group.ClipPath.Scale(PointsPerCssPixel, PointsPerCssPixel);
        Action<PdfCore.PdfPageCanvas> addClip = target => target.SourceClip(
            clipX,
            clipY,
            clipPath,
            clipped => {
                foreach (HtmlRenderVisual child in InPaintOrder(group.Visuals)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    AddVisual(clipped, child, webFonts, imageResources, conversionReport, surfaceWidth, surfaceHeight, interactiveFormControls, cancellationToken, textAsSpan, clip, logicalTextOwned, pagePaint);
                }
            });
        if (clipX < 0D || clipY < 0D) {
            canvas.Effect(OfficeTransform.Identity, 1D, addClip);
        } else if (!activeClip.HasValue
                   && (clipX + clipPath.Width > surfaceWidth * PointsPerCssPixel
                       || clipY + clipPath.Height > surfaceHeight * PointsPerCssPixel)) {
            canvas.SourceClip(0D, 0D, surfaceWidth * PointsPerCssPixel, surfaceHeight * PointsPerCssPixel, addClip);
        } else {
            addClip(canvas);
        }
    }

    private static void AddAnchorFragment(PdfCore.PdfPageCanvas canvas, HtmlRenderAnchorFragment fragment) {
        double x = fragment.X * PointsPerCssPixel;
        double y = fragment.Y * PointsPerCssPixel;
        double width = fragment.Width * PointsPerCssPixel;
        double height = fragment.Height * PointsPerCssPixel;
        if (IsFragmentLink(fragment.LinkUri)) {
            canvas.LinkToNamedDestination(MapNamedDestination(fragment.LinkUri!.Substring(1)),
                global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), fragment.LinkContents);
            return;
        }
        OfficeShape area = OfficeShape.Rectangle(width, height);
        area.FillColor = null;
        area.StrokeColor = null;
        canvas.Shape(area, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), style: new PdfCore.PdfDrawingStyle { Decorative = true }, linkUri: fragment.LinkUri, linkContents: fragment.LinkContents);
    }

    private static void AddShape(
        PdfCore.PdfPageCanvas canvas,
        HtmlRenderShape visual,
        PdfImageResourceCache imageResources,
        PdfCore.PdfConversionReport conversionReport,
        CancellationToken cancellationToken,
        bool suppressLink) {
        PdfCore.DrawingBlock? sharedBlock = imageResources.FindShapeBlock(visual);
        if (sharedBlock != null && visual.LinkUri == null && visual.X >= 0D && visual.Y >= 0D) {
            AddShapeBlock(canvas, sharedBlock, visual, visual.X * PointsPerCssPixel, visual.Y * PointsPerCssPixel);
            return;
        }
        var drawing = new OfficeDrawing(visual.Width, visual.Height);
        // InnerShape is a private immutable snapshot; public Shape reads clone it.
        // This scene stays private and neither the adapter nor writer edits the descriptor.
        drawing.AddShapeSnapshot(visual.InnerShape, 0D, 0D);
        if (TryAddRasterizedGradient(canvas, visual, drawing, imageResources, conversionReport, cancellationToken, suppressLink)) return;
        double x = visual.X * PointsPerCssPixel;
        double y = visual.Y * PointsPerCssPixel;
        double drawingX = Math.Max(0D, x);
        double drawingY = Math.Max(0D, y);
        OfficeTransform transform = OfficeTransform.Translate(Math.Min(0D, x), Math.Min(0D, y));
        bool fragmentLink = !suppressLink && IsFragmentLink(visual.LinkUri);
        if (transform == OfficeTransform.Identity && visual.LinkUri == null) {
            // A table repeats the same few backgrounds and borders in every cell, so they share one block.
            AddShapeBlock(canvas, imageResources.AddShapeBlock(visual, drawing), visual, drawingX, drawingY);
        } else if (transform == OfficeTransform.Identity) {
            // Most box and grid paint lies on the page; add it without a deferred callback per shape.
            AddShapeDrawing(canvas, drawing, drawingX, drawingY, visual, suppressLink, fragmentLink);
        } else {
            AddTransformedShapeDrawing(canvas, transform, drawing, drawingX, drawingY, visual, suppressLink, fragmentLink);
        }
        if (fragmentLink) {
            canvas.LinkToNamedDestination(
                MapNamedDestination(visual.LinkUri!.Substring(1)),
                global::OfficeIMO.OfficeLength.Points(visual.X * PointsPerCssPixel),
                global::OfficeIMO.OfficeLength.Points(visual.Y * PointsPerCssPixel),
                global::OfficeIMO.OfficeLength.Points(visual.Width * PointsPerCssPixel),
                global::OfficeIMO.OfficeLength.Points(visual.Height * PointsPerCssPixel),
                visual.Source);
        }
    }

    private static void AddShapeBlock(PdfCore.PdfPageCanvas canvas, PdfCore.DrawingBlock block, HtmlRenderShape visual, double x, double y) =>
        canvas.DrawingBlockShared(block, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y),
            global::OfficeIMO.OfficeLength.Points(visual.Width * PointsPerCssPixel), global::OfficeIMO.OfficeLength.Points(visual.Height * PointsPerCssPixel));

    // Captures live here so the ordinary untransformed path allocates no closure.
    private static void AddTransformedShapeDrawing(PdfCore.PdfPageCanvas canvas, OfficeTransform transform, OfficeDrawing drawing,
        double drawingX, double drawingY, HtmlRenderShape visual, bool suppressLink, bool fragmentLink) =>
        canvas.Effect(transform, 1D, target => AddShapeDrawing(target, drawing, drawingX, drawingY, visual, suppressLink, fragmentLink));

    private static void AddShapeDrawing(PdfCore.PdfPageCanvas target, OfficeDrawing drawing, double drawingX, double drawingY,
        HtmlRenderShape visual, bool suppressLink, bool fragmentLink) =>
        target.DrawingSnapshot(
            drawing,
            global::OfficeIMO.OfficeLength.Points(drawingX),
            global::OfficeIMO.OfficeLength.Points(drawingY),
            global::OfficeIMO.OfficeLength.Points(visual.Width * PointsPerCssPixel),
            global::OfficeIMO.OfficeLength.Points(visual.Height * PointsPerCssPixel),
            style: new PdfCore.PdfDrawingStyle { Decorative = true },
            linkUri: suppressLink || fragmentLink ? null : visual.LinkUri,
            linkContents: suppressLink || visual.LinkUri == null || fragmentLink ? null : visual.Source);

    private static bool IsFragmentLink(string? link) =>
        link != null && link.Length > 1 && link[0] == '#';

    private static string DecodeFragmentName(string name) {
        try {
            return System.Uri.UnescapeDataString(name);
        } catch (System.UriFormatException) {
            return name;
        }
    }

    private const string NamedDestinationKeyPrefix = "html-fragment:";
    private static string MapNamedDestination(string name) => NamedDestinationKeyPrefix + name;

    private static PdfCore.PdfCanvasTextStructureRole MapStructureRole(string? semanticRole) {
        if (semanticRole == "heading-1") return PdfCore.PdfCanvasTextStructureRole.Heading1;
        if (semanticRole == "heading-2") return PdfCore.PdfCanvasTextStructureRole.Heading2;
        if (semanticRole == "heading-3") return PdfCore.PdfCanvasTextStructureRole.Heading3;
        if (semanticRole == "heading-4") return PdfCore.PdfCanvasTextStructureRole.Heading4;
        if (semanticRole == "heading-5") return PdfCore.PdfCanvasTextStructureRole.Heading5;
        if (semanticRole == "heading-6") return PdfCore.PdfCanvasTextStructureRole.Heading6;
        return semanticRole == "span" ? PdfCore.PdfCanvasTextStructureRole.Span : PdfCore.PdfCanvasTextStructureRole.Paragraph;
    }

    private static void ReportImagePayloadOmitted(PdfCore.PdfConversionReport report, HtmlRenderImage image, string reason) {
        report.Add(new PdfCore.PdfConversionWarning(
            "OfficeIMO.Html.Pdf",
            HtmlPdfDiagnosticCodes.ImagePayloadOmitted,
            image.Source ?? "html-image",
            "An image payload could not be embedded in the PDF: " + reason,
            OfficeDiagnosticSeverity.Warning,
            OfficeConversionLossKind.Omission));
    }
}
