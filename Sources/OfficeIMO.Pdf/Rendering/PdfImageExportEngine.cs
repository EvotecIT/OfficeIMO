using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// The one PDF page-image engine. Image exports, per-page render reports, viewing and printing all render pages here, so
/// every option in <see cref="PdfImageExportOptions"/> means the same on each of them.
/// </summary>
internal static class PdfImageExportEngine {
    // Await each consumer in page order. Pages render in windows of MaxDegreeOfParallelism, as in synchronous export,
    // under the same aggregate encoding budget, diagnostic policy and timeout.
    internal static async Task ExportEachAsync(PdfReadDocument document, PdfImageExportOptions options,
        OfficeImageExportAsyncConsumer consumer, IReadOnlyList<OfficeDiagnostic>? initialDiagnostics = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(consumer, nameof(consumer));
        PdfImageExportOptions effective = CreateExportSnapshot(options);
        int[] pages = ResolvePages(document, effective);
        var encodingBudget = new OfficeImageExportEncodingBudget(effective.MaxOutputBytes);
        await OfficeImageExportBatchProcessor.RunAsyncWithPreflight(effective,
            _ => Task.FromResult<int?>(pages.Length),
            async (accept, token) => {
                DemandExport(document, effective);
                await ForEachOrderedAsync(pages, effective.MaxDegreeOfParallelism,
                    (pageNumber, renderToken) => ExportCore(document, pageNumber, effective, initialDiagnostics, encodingBudget, renderToken),
                    accept, token).ConfigureAwait(false);
            }, consumer, cancellationToken).ConfigureAwait(false);
    }

    internal static IReadOnlyList<OfficeImageExportResult> Export(
        Func<CancellationToken, PdfReadDocument> documentFactory,
        PdfImageExportOptions options,
        IReadOnlyList<OfficeDiagnostic>? initialDiagnostics = null,
        Func<IReadOnlyList<OfficeDiagnostic>>? diagnosticsFactory = null,
        CancellationToken cancellationToken = default) {
        var results = new List<OfficeImageExportResult>();
        ExportEach(documentFactory, options, results.Add, initialDiagnostics, diagnosticsFactory, cancellationToken);
        return results.AsReadOnly();
    }

    internal static void ExportEach(
        Func<CancellationToken, PdfReadDocument> documentFactory,
        PdfImageExportOptions options,
        OfficeImageExportConsumer consumer,
        IReadOnlyList<OfficeDiagnostic>? initialDiagnostics = null,
        Func<IReadOnlyList<OfficeDiagnostic>>? diagnosticsFactory = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(documentFactory, nameof(documentFactory));
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(consumer, nameof(consumer));
        PdfImageExportOptions effective = CreateExportSnapshot(options);
        using OfficeImageExportExecutionScope execution = OfficeImageExportExecutionScope.Start(
            effective.RenderTimeout,
            cancellationToken);
        try {
            PdfReadDocument document = documentFactory(execution.Token);
            execution.ThrowIfCancellationRequested();
            IReadOnlyList<OfficeDiagnostic>? diagnostics = initialDiagnostics;
            if (diagnosticsFactory != null) {
                var combined = new List<OfficeDiagnostic>();
                if (initialDiagnostics != null) combined.AddRange(initialDiagnostics);
                combined.AddRange(diagnosticsFactory());
                diagnostics = combined.AsReadOnly();
            }
            ExportEach(document, effective, consumer, diagnostics, execution.Token);
            execution.ThrowIfCancellationRequested();
        } catch (OperationCanceledException exception) when (execution.IsTimeoutCancellation(exception)) {
            throw execution.CreateTimeoutException(exception);
        }
    }

    internal static IReadOnlyList<OfficeImageExportResult> Export(
        PdfReadDocument document,
        PdfImageExportOptions options,
        IReadOnlyList<OfficeDiagnostic>? initialDiagnostics = null,
        CancellationToken cancellationToken = default) {
        var results = new List<OfficeImageExportResult>();
        ExportEach(document, options, results.Add, initialDiagnostics, cancellationToken);
        return results.AsReadOnly();
    }

    internal static void ExportEach(
        PdfReadDocument document,
        PdfImageExportOptions options,
        OfficeImageExportConsumer consumer,
        IReadOnlyList<OfficeDiagnostic>? initialDiagnostics = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(consumer, nameof(consumer));
        PdfImageExportOptions effective = CreateExportSnapshot(options);
        using OfficeImageExportExecutionScope execution = OfficeImageExportExecutionScope.Start(
            effective.RenderTimeout,
            cancellationToken);
        try {
            int[] pages = ResolvePages(document, effective);
            DemandExport(document, effective);
            var encodingBudget = new OfficeImageExportEncodingBudget(effective.MaxOutputBytes);
            OfficeImageExportBatchProcessor.ForEachOrdered(
                pages,
                effective.MaxDegreeOfParallelism,
                (pageNumber, _, token) => ExportCore(document, pageNumber, effective, initialDiagnostics, encodingBudget, token),
                consumer,
                execution.Token,
                effective);
            execution.ThrowIfCancellationRequested();
        } catch (OperationCanceledException exception) when (execution.IsTimeoutCancellation(exception)) {
            throw execution.CreateTimeoutException(exception);
        }
    }

    /// <summary>Exports one loaded page. The page is the selection, and a lone page has no document to check printing against.</summary>
    internal static OfficeImageExportResult Export(PdfReadPage page, PdfImageExportOptions options, CancellationToken cancellationToken = default) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(options, nameof(options));
        PdfImageExportOptions effective = CreateExportSnapshot(options);
        if (effective.PageSelector != null) throw new ArgumentException("A single loaded page is already selected, so PageSelector must stay null.", nameof(options));
        if (effective.Target == PdfImageTarget.Print) throw new ArgumentException("Printing checks document permissions, so render a loaded page for printing through its document.", nameof(options));
        page.DemandVisualContentExtraction();
        using OfficeImageExportExecutionScope execution = OfficeImageExportExecutionScope.Start(effective.RenderTimeout, cancellationToken);
        try {
            effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, 0));
            PdfPageRender render = RenderCore(page, null, effective, null,
                new OfficeImageExportEncodingBudget(effective.MaxOutputBytes), execution.Token);
            OfficeImageExportResult result = effective.EnsureAccepted(render.ToResult(effective.Format));
            execution.ThrowIfCancellationRequested();
            effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, name: result.Name));
            return result;
        } catch (OperationCanceledException exception) when (execution.IsTimeoutCancellation(exception)) {
            throw execution.CreateTimeoutException(exception);
        }
    }

    /// <summary>Renders the selected pages to per-page reports, as <see cref="PdfDocumentRenderer.Pages"/> returns them.</summary>
    internal static IReadOnlyList<PdfPageRenderResult> RenderPages(
        Func<CancellationToken, PdfReadDocument> getDocument,
        PdfImageExportOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(getDocument, nameof(getDocument));
        // One detached snapshot decides extraction permission and produces the output, so changes the caller makes to
        // its options during the render cannot select SVG, a codec, a shaping provider, or another font afterwards.
        PdfImageExportOptions effective = (options ?? new PdfImageExportOptions()).CreateEffectiveImageExportOptions<PdfImageExportOptions>();
        using OfficeImageExportExecutionScope execution = OfficeImageExportExecutionScope.Start(effective.RenderTimeout, cancellationToken);
        try {
            execution.Token.ThrowIfCancellationRequested();
            PdfReadDocument document = getDocument(execution.Token);
            Guard.NotNull(document, nameof(document));
            execution.Token.ThrowIfCancellationRequested();
            int[] pages = ResolvePages(document, effective);
            if (pages.Length > effective.MaxOutputs) {
                throw OfficeImageBatchLimit.Exceeded(nameof(OfficeImageExportOptions.MaxOutputs), pages.Length, effective.MaxOutputs);
            }
            DemandTarget(document, effective);
            var encodingBudget = new OfficeImageExportEncodingBudget(effective.MaxOutputBytes);
            var tracker = new OfficeImageExportBatchTracker(effective);
            var results = new List<PdfPageRenderResult>(pages.Length);
            effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, 0));
            ForEachOrdered(pages, effective.MaxDegreeOfParallelism,
                (pageNumber, token) => RenderPageResult(document, pageNumber, effective, encodingBudget, token),
                rendered => {
                    if (rendered.Image != null) tracker.Add(rendered.Image);
                    results.Add(rendered.Result);
                    effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, results.Count,
                        name: "Page " + rendered.Result.PageNumber));
                },
                execution.Token);
            execution.ThrowIfCancellationRequested();
            return results.AsReadOnly();
        } catch (OperationCanceledException exception) when (execution.IsTimeoutCancellation(exception)) {
            throw execution.CreateTimeoutException(exception);
        }
    }

    /// <summary>Renders one page of a loaded document to a per-page report, for callers that schedule pages themselves.</summary>
    internal static PdfPageRenderResult RenderPage(PdfReadDocument document, int pageNumber, PdfImageExportOptions options,
        CancellationToken cancellationToken) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(options, nameof(options));
        PdfImageExportOptions effective = options.CreateEffectiveImageExportOptions<PdfImageExportOptions>();
        ValidatePageNumber(document, pageNumber);
        DemandTarget(document, effective);
        return RenderPageResult(document, pageNumber, effective, new OfficeImageExportEncodingBudget(effective.MaxOutputBytes),
            cancellationToken).Result;
    }

    /// <summary>Renders one page to pixels for a caller that uses them in process, skipping PNG encoding.</summary>
    internal static (OfficeRasterImage Raster, PdfPageRenderResult Result) RenderRaster(
        Func<CancellationToken, PdfReadDocument> getDocument, int pageNumber, PdfImageExportOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(getDocument, nameof(getDocument));
        PdfImageExportOptions effective = (options ?? new PdfImageExportOptions()).CreateEffectiveImageExportOptions<PdfImageExportOptions>();
        if (!effective.Format.IsRaster()) throw new ArgumentException("In-process page pixels need a raster format.", nameof(options));
        using OfficeImageExportExecutionScope execution = OfficeImageExportExecutionScope.Start(effective.RenderTimeout, cancellationToken);
        try {
            execution.Token.ThrowIfCancellationRequested();
            PdfReadDocument document = getDocument(execution.Token);
            ValidatePageNumber(document, pageNumber);
            DemandTarget(document, effective);
            var timer = Stopwatch.StartNew();
            PdfPageRender render = RenderCore(document, pageNumber, effective, null,
                new OfficeImageExportEncodingBudget(effective.MaxOutputBytes), execution.Token, keepRaster: true);
            timer.Stop();
            execution.ThrowIfCancellationRequested();
            if (effective.LossPolicy == OfficeLossPolicy.Fail) {
                OfficeImageExportEvidence.CreateReport(render.Source, effective.Format, render.Diagnostics, 1, timer.Elapsed).ThrowIfLoss();
            }
            return (render.Raster!, new PdfPageRenderResult(pageNumber, effective.Format, Array.Empty<byte>(), render.Width, render.Height,
                timer.Elapsed, render.CapabilityDiagnostics, effective.MaxDiagnosticCharactersPerPage, ExportMessages(render)));
        } catch (OperationCanceledException error) when (execution.IsTimeoutCancellation(error)) {
            throw execution.CreateTimeoutException(error);
        }
    }

    private static PdfImageExportOptions CreateExportSnapshot(PdfImageExportOptions options) {
        PdfImageExportOptions effective = options.CreateEffectiveImageExportOptions<PdfImageExportOptions>();
        effective.RejectContinueOnError();
        return effective;
    }

    private static int[] ResolvePages(PdfReadDocument document, PdfImageExportOptions options) =>
        options.PageSelector?.ResolveSelection(document.Pages.Count).ToPageNumbers(document.Pages.Count, nameof(options.PageSelector))
        ?? Enumerable.Range(1, document.Pages.Count).ToArray();

    private static void ValidatePageNumber(PdfReadDocument document, int pageNumber) {
        if (pageNumber <= 0 || pageNumber > document.Pages.Count) {
            throw new ArgumentOutOfRangeException(nameof(pageNumber), pageNumber, "Page number must refer to an existing one-based PDF page.");
        }
    }

    // Image export hands the page content to the caller, so a display export needs the content-extraction permission that
    // PdfReadPage.ToDrawing demands. Viewing through Render shows the page as a viewer would and checks only printing.
    private static void DemandExport(PdfReadDocument document, PdfImageExportOptions options) {
        if (options.Target == PdfImageTarget.Display) document.DemandContentExtraction("visual content");
        DemandTarget(document, options);
    }

    // Printing checks the printing permission once per call. A document that permits only low-quality printing keeps its
    // source detail at 150 DPI or below.
    private static void DemandTarget(PdfReadDocument document, PdfImageExportOptions options) {
        if (options.Target != PdfImageTarget.Print) return;
        PdfPermissionPolicy policy = document.PermissionPolicy;
        PdfPermissionAuthorization.DemandPrinting(document.Security, policy);
        if (!document.Security.HasEncryption || document.Security.HasOwnerAuthorization ||
            policy == PdfPermissionPolicy.IgnoreRestrictions || document.Security.AllowsHighQualityPrinting == true) return;
        // SVG keeps text and paths as vectors that print at any resolution, so only raster output can honour the limit.
        if (options.Format == OfficeImageExportFormat.Svg) {
            throw new PdfPermissionDeniedException(PdfStandardPermissions.HighQualityPrint,
                document.Security.PasswordAuthenticationRole, "This document permits only raster printing at 150 DPI or below, not SVG.");
        }
        if (options.UnitScale * 72D > 150D + 1e-9) {
            throw new PdfPermissionDeniedException(PdfStandardPermissions.HighQualityPrint,
                document.Security.PasswordAuthenticationRole, "This document permits raster printing only at 150 DPI or below.");
        }
    }

    private static OfficeImageExportResult ExportCore(
        PdfReadDocument document,
        int pageNumber,
        PdfImageExportOptions options,
        IReadOnlyList<OfficeDiagnostic>? initialDiagnostics,
        OfficeImageExportEncodingBudget encodingBudget,
        CancellationToken cancellationToken) {
        PdfPageRender render = RenderCore(document, pageNumber, options, initialDiagnostics, encodingBudget, cancellationToken);
        return Accept(render, options, encodingBudget);
    }

    // A rejected page gives its reserved bytes back, so with ContinueOnError it does not use up the aggregate MaxOutputBytes.
    private static OfficeImageExportResult Accept(PdfPageRender render, PdfImageExportOptions options, OfficeImageExportEncodingBudget encodingBudget) {
        try {
            return options.EnsureAccepted(render.ToResult(options.Format));
        } catch {
            encodingBudget.Release(render.Bytes.Length);
            throw;
        }
    }

    private static (PdfPageRenderResult Result, OfficeImageExportResult? Image) RenderPageResult(
        PdfReadDocument document,
        int pageNumber,
        PdfImageExportOptions options,
        OfficeImageExportEncodingBudget encodingBudget,
        CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        IReadOnlyList<PdfRenderCapabilityDiagnostic> capabilityDiagnostics = Array.Empty<PdfRenderCapabilityDiagnostic>();
        try {
            // A failed page still reports the capability warnings found before the failure.
            PdfPageRender render = RenderCore(document, pageNumber, options, null, encodingBudget, cancellationToken,
                reportCapabilityDiagnostics: found => capabilityDiagnostics = found);
            capabilityDiagnostics = render.CapabilityDiagnostics;
            OfficeImageExportResult image = Accept(render, options, encodingBudget);
            timer.Stop();
            return (new PdfPageRenderResult(pageNumber, options.Format, render.Bytes, render.Width, render.Height, timer.Elapsed,
                capabilityDiagnostics, options.MaxDiagnosticCharactersPerPage, ExportMessages(render)), image);
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception ex) when (options.ContinueOnError && ex is not OutOfMemoryException && ex is not StackOverflowException) {
            timer.Stop();
            string prefix = ex.GetType().Name + ": ";
            string message = ex.Message;
            int length = (int)Math.Min(options.MaxDiagnosticCharactersPerPage, (long)prefix.Length + message.Length);
            var characters = new char[length];
            int prefixLength = Math.Min(prefix.Length, length);
            prefix.CopyTo(0, characters, 0, prefixLength);
            if (length > prefixLength) message.CopyTo(0, characters, prefixLength, length - prefixLength);
            return (new PdfPageRenderResult(pageNumber, options.Format, null, 0, 0, timer.Elapsed,
                capabilityDiagnostics, options.MaxDiagnosticCharactersPerPage, new[] { new string(characters) }), null);
        }
    }

    // Export warnings such as an omitted image or a reduced scale, ahead of the capability diagnostics the result lists itself.
    private static string[]? ExportMessages(PdfPageRender render) {
        List<string>? messages = null;
        foreach (OfficeDiagnostic diagnostic in render.Diagnostics) {
            bool capability = false;
            foreach (PdfRenderCapabilityDiagnostic item in render.CapabilityDiagnostics) {
                if (string.Equals(item.Code, diagnostic.Code, StringComparison.Ordinal)) {
                    capability = true;
                    break;
                }
            }
            if (!capability) (messages ??= new List<string>()).Add(diagnostic.Code + ": " + diagnostic.Message);
        }
        return messages?.ToArray();
    }

    // Raster output exposes only pixels, which viewing permits without content-copy permission. SVG carries text and source
    // images, and caller codecs, shaping providers, and provider-loaded font programs receive source content, so those
    // still require extraction permission.
    private static bool ProducesPixelsOnly(PdfImageExportOptions options) =>
        options.Format.IsRaster() &&
        options.ImageCodec is null &&
        options.TextShapingProvider is null &&
        options.Fonts.Faces.All(face => face.HasBuiltInProgram);

    private static PdfPageRender RenderCore(
        PdfReadDocument document,
        int pageNumber,
        PdfImageExportOptions options,
        IReadOnlyList<OfficeDiagnostic>? initialDiagnostics,
        OfficeImageExportEncodingBudget encodingBudget,
        CancellationToken cancellationToken,
        bool keepRaster = false,
        Action<IReadOnlyList<PdfRenderCapabilityDiagnostic>>? reportCapabilityDiagnostics = null) =>
        RenderCore(document.Pages[pageNumber - 1], pageNumber, options, initialDiagnostics, encodingBudget, cancellationToken, keepRaster,
            reportCapabilityDiagnostics);

    private static PdfPageRender RenderCore(
        PdfReadPage page,
        int? pageNumber,
        PdfImageExportOptions options,
        IReadOnlyList<OfficeDiagnostic>? initialDiagnostics,
        OfficeImageExportEncodingBudget encodingBudget,
        CancellationToken cancellationToken,
        bool keepRaster = false,
        Action<IReadOnlyList<PdfRenderCapabilityDiagnostic>>? reportCapabilityDiagnostics = null) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeImageExportFormat format = options.Format;
        string name = pageNumber.HasValue ? "Page " + pageNumber.Value : "Page";
        string source = pageNumber.HasValue ? "PDF page " + pageNumber.Value : "PDF page";
        // The capability scan and the drawing read the same page content; decode it once for both.
        using PdfReadPage.DecodedContentReuseScope contentReuse = page.ReuseDecodedContent();
        IReadOnlyList<PdfRenderCapabilityDiagnostic> ReadCapabilityDiagnostics() {
            IReadOnlyList<PdfRenderCapabilityDiagnostic> found = page.GetRenderCapabilityDiagnostics(
                options.MaxDiagnosticsPerPage, options.MaxDiagnosticCharactersPerPage, cancellationToken);
            // Raster output composites knockout groups; only SVG has no equivalent for them.
            if (format.IsRaster() && found.Any(static item => item.Code == PdfRenderCapabilities.KnockoutGroupId)) {
                found = found.Where(static item => item.Code != PdfRenderCapabilities.KnockoutGroupId).ToArray();
            }
            reportCapabilityDiagnostics?.Invoke(found);
            return found;
        }

        OfficeRasterExportPlan plan = default;
        IReadOnlyList<PdfRenderCapabilityDiagnostic> renderDegradations = Array.Empty<PdfRenderCapabilityDiagnostic>();
        void ReportRenderDegradations(IReadOnlyList<PdfRenderCapabilityDiagnostic> skipped) => renderDegradations = skipped;
        void Configure(OfficeDrawing scene) => scene.ApplyImageExportOptions(options);
        bool printing = options.Target == PdfImageTarget.Print;
        OfficeDrawing CreateScene(bool defersLargeImages) {
            var pageSize = page.GetVisualPageSize();
            double functionScale;
            if (format.IsRaster()) {
                plan = OfficeRasterExportPlanner.Resolve(pageSize.Width, pageSize.Height, format, options, source);
                functionScale = plan.Limit.Scale;
            } else if (format == OfficeImageExportFormat.Svg) {
                functionScale = options.GetEffectiveScale(pageSize.Width, pageSize.Height);
            } else {
                throw new ArgumentOutOfRangeException(nameof(options), format, "Unsupported image export format.");
            }
            return ProducesPixelsOnly(options)
                ? page.ToDisplayDrawing(cancellationToken, Configure, functionScale, options.MaxRasterPixels, printing: printing,
                    reportRenderDegradations: ReportRenderDegradations, defersLargeImages: defersLargeImages)
                : page.ToDrawing(cancellationToken, Configure, functionScale, options.MaxRasterPixels, ReportRenderDegradations, printing);
        }

        var diagnostics = new List<OfficeDiagnostic>(initialDiagnostics ?? Array.Empty<OfficeDiagnostic>());
        int pageDiagnosticsStart = diagnostics.Count;
        IOfficeRasterImageCodec? callerCodec = options.ImageCodec == null
            ? null : new PixelLimitedCodec(options.ImageCodec, options.MaxRasterPixels);
        var fallbackCodec = new OfficeRasterImageFallbackCodec(callerCodec, diagnostics, source);
        OfficeRasterImage RenderScene(bool defersLargeImages) {
            OfficeDrawing scene = CreateScene(defersLargeImages);
            scene.AppendFontDiagnostics(diagnostics, source);
            if (plan.Diagnostic != null) diagnostics.Add(plan.Diagnostic);
            cancellationToken.ThrowIfCancellationRequested();
            return OfficeDrawingRasterRenderer.Render(scene, new OfficeDrawingRasterRenderOptions {
                Scale = plan.Limit.Scale,
                Background = options.BackgroundColor,
                ImageCodec = fallbackCodec,
                TextShapingProvider = options.TextShapingProvider,
                TextShapingLanguage = options.TextShapingLanguage,
                DiagnosticSink = diagnostics,
                DiagnosticSource = source,
                MaxRasterPixels = options.MaxRasterPixels,
                PdfRasterConventions = true,
                CancellationToken = cancellationToken
            });
        }

        // The page is drawn before the scan of its capabilities, which then need not decode the images again.
        OfficeDrawing? drawing = null;
        OfficeRasterImage? raster = null;
        try {
            if (!format.IsRaster()) {
                drawing = CreateScene(defersLargeImages: false);
                drawing.AppendFontDiagnostics(diagnostics, source);
            } else {
                try {
                    raster = RenderScene(defersLargeImages: true);
                } catch (PdfDeferredImageException) {
                    // A damaged image takes the way that decides what replaces it before anything is drawn.
                    diagnostics.RemoveRange(pageDiagnosticsStart, diagnostics.Count - pageDiagnosticsStart);
                    fallbackCodec = new OfficeRasterImageFallbackCodec(callerCodec, diagnostics, source);
                    raster = RenderScene(defersLargeImages: false);
                }
            }
        } catch {
            // The page is still reported with its diagnostics, and an error of the scan goes before one of the drawing.
            ReadCapabilityDiagnostics();
            throw;
        }
        IReadOnlyList<PdfRenderCapabilityDiagnostic> capabilityDiagnostics = ReadCapabilityDiagnostics();
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes;
        int width;
        int height;
        if (drawing != null) {
            double scale = options.GetEffectiveScale(drawing.Width, drawing.Height);
            drawing = AddBackground(drawing, options.BackgroundColor);
            bytes = encodingBudget.EncodeWithinRemainingBudget(
                remaining => {
                    long maximumBytes = Math.Min(remaining, options.MaxOutputBytesPerPage);
                    try {
                        return OfficeDrawingSvgExporter.ToSvgBytes(
                            drawing,
                            options.GetSvgRootScale(scale),
                            options.SvgSizeUnit,
                            fallbackCodec,
                            resourceIdPrefix: options.SvgResourceIdPrefix,
                            maximumUtf8Bytes: maximumBytes,
                            cancellationToken: cancellationToken, maximumRasterPixels: options.MaxRasterPixels,
                            diagnosticSink: diagnostics, diagnosticSource: source);
                    } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.ImageExportBatch && maximumBytes < remaining) {
                        throw PdfReadLimit.RenderOutputExceeded(nameof(options.MaxOutputBytesPerPage), options.MaxOutputBytesPerPage, exception.Actual);
                    }
                },
                cancellationToken);
            width = options.GetSvgReportedDimension(drawing.Width * scale);
            height = options.GetSvgReportedDimension(drawing.Height * scale);
        } else {
            width = raster!.Width;
            height = raster.Height;
            if (keepRaster) {
                bytes = Array.Empty<byte>();
            } else {
                bytes = OfficeRasterImageEncoder.Encode(raster, format, plan.CreateEncodingOptions(), encodingBudget, cancellationToken);
                raster.ReleaseTransientPixels();
                raster = null;
            }
        }
        if (bytes.LongLength > options.MaxOutputBytesPerPage) {
            encodingBudget.Release(bytes.Length);
            throw PdfReadLimit.RenderOutputExceeded(nameof(options.MaxOutputBytesPerPage), options.MaxOutputBytesPerPage, bytes.LongLength);
        }
        cancellationToken.ThrowIfCancellationRequested();

        bool rasterElementOmitted = false;
        for (int index = pageDiagnosticsStart; index < diagnostics.Count && !rasterElementOmitted; index++) {
            rasterElementOmitted = diagnostics[index].Code == OfficeRasterWorkLimitException.DiagnosticCode;
        }
        capabilityDiagnostics = AppendRenderDegradations(capabilityDiagnostics, renderDegradations, rasterElementOmitted,
            options.MaxDiagnosticsPerPage);
        diagnostics.InsertRange(pageDiagnosticsStart, MapDiagnostics(capabilityDiagnostics, source, options));
        return new PdfPageRender(bytes, raster, width, height, name, source, diagnostics, capabilityDiagnostics);
    }

    /// <summary>
    /// Adds the content a render skipped while drawing to the page's pre-scanned capability diagnostics, within the
    /// per-page diagnostic count.
    /// </summary>
    private static IReadOnlyList<PdfRenderCapabilityDiagnostic> AppendRenderDegradations(
        IReadOnlyList<PdfRenderCapabilityDiagnostic> capabilityDiagnostics,
        IReadOnlyList<PdfRenderCapabilityDiagnostic> renderDegradations,
        bool rasterElementOmitted,
        int maximumDiagnostics) {
        if (renderDegradations.Count == 0 && !rasterElementOmitted) return capabilityDiagnostics;
        var merged = new List<PdfRenderCapabilityDiagnostic>(capabilityDiagnostics);
        foreach (PdfRenderCapabilityDiagnostic degradation in renderDegradations) {
            if (merged.Count >= maximumDiagnostics) return merged;
            if (!merged.Any(existing => existing.Code == degradation.Code && existing.Subject == degradation.Subject)) merged.Add(degradation);
        }
        if (rasterElementOmitted && merged.Count < maximumDiagnostics) {
            merged.Add(new PdfRenderCapabilityDiagnostic(PdfRenderCapabilities.Get(PdfRenderCapabilities.RasterWorkLimitId)));
        }
        return merged;
    }

    private static List<OfficeDiagnostic> MapDiagnostics(
        IReadOnlyList<PdfRenderCapabilityDiagnostic> source,
        string diagnosticSource,
        PdfImageExportOptions options) {
        var diagnostics = new List<OfficeDiagnostic>(source.Count);
        for (int index = 0; index < source.Count; index++) {
            PdfRenderCapabilityDiagnostic diagnostic = source[index];
            if (options.GetStandardFontFaces(diagnostic.StandardFont) is { } faces) {
                diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Information,
                    diagnostic.Code, "Rendered standard PDF text with the supplied " + faces + " faces.",
                    diagnosticSource, OfficeConversionLossKind.None));
                continue;
            }
            OfficeDiagnosticSeverity severity =
                diagnostic.SupportLevel == PdfRenderSupportLevel.Supported
                    ? OfficeDiagnosticSeverity.Information
                    : OfficeDiagnosticSeverity.Warning;
            diagnostics.Add(OfficeImageExportDiagnostics.Create(
                severity,
                diagnostic.Code,
                diagnostic.Message,
                diagnosticSource,
                diagnostic.LossKind));
        }
        return diagnostics;
    }

    internal static IReadOnlyList<OfficeDiagnostic> MapConversionDiagnostics(
        PdfDocumentConversionResult conversion) {
        Guard.NotNull(conversion, nameof(conversion));
        var diagnostics = new List<OfficeDiagnostic>(conversion.Warnings.Count);
        for (int index = 0; index < conversion.Warnings.Count; index++) {
            PdfConversionWarning warning = conversion.Warnings[index];
            diagnostics.Add(OfficeImageExportDiagnostics.Create(
                warning.Severity switch {
                    OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                    OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                    _ => OfficeDiagnosticSeverity.Information
                },
                warning.Code,
                warning.Message,
                string.IsNullOrWhiteSpace(warning.Source) ? warning.Converter : warning.Source,
                warning.LossKind));
        }
        foreach (OfficeConversionReport report in conversion.SourceConversionReports) {
            bool hasTypedLoss = false;
            foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
                hasTypedLoss |= diagnostic.LossKind != OfficeConversionLossKind.None;
                diagnostics.Add(diagnostic);
            }
            if (report.HasLoss && !hasTypedLoss) {
                diagnostics.Add(OfficeImageExportDiagnostics.Create(
                    OfficeDiagnosticSeverity.Error,
                    "source-conversion-diagnostic-contract-mismatch",
                    "An upstream conversion stage reported aggregate loss without a typed fidelity diagnostic.",
                    "source-conversion-report",
                    OfficeConversionLossKind.Failure));
            }
        }
        return diagnostics.AsReadOnly();
    }

    internal static OfficeDrawing AddBackground(OfficeDrawing drawing, OfficeColor color) {
        var composed = new OfficeDrawing(drawing.Width, drawing.Height) { SvgTextAsPaths = drawing.SvgTextAsPaths };
        composed.Fonts.AddRange(drawing.Fonts);
        composed.TextShapingProvider = drawing.TextShapingProvider;
        composed.TextShapingLanguage = drawing.TextShapingLanguage;
        OfficeShape background = OfficeShape.Rectangle(drawing.Width, drawing.Height);
        background.FillColor = color;
        background.StrokeWidth = 0D;
        composed.AddShape(background, 0D, 0D);
        composed.AddClippedDrawing(
            drawing.CreateCompositionSource(),
            0D,
            0D,
            OfficeClipPath.Rectangle(drawing.Width, drawing.Height));
        if (drawing.PostCompositionColorTransform != null)
            composed.SetPostCompositionColorTransform(drawing.PostCompositionColorTransform);
        return composed;
    }

    // Renders items in windows of the given degree and hands results to the consumer in source order. A degree of one is
    // strictly sequential. The shared processor's ForEachOrdered does the same for OfficeImageExportResult batches.
    private static void ForEachOrdered<TResult>(int[] items, int degree,
        Func<int, CancellationToken, TResult> render, Action<TResult> consume, CancellationToken cancellationToken) {
        if (degree <= 1 || items.Length <= 1) {
            for (int index = 0; index < items.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                consume(render(items[index], cancellationToken));
            }
            return;
        }
        for (int offset = 0; offset < items.Length; offset += degree) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(degree, items.Length - offset);
            var tasks = new Task<TResult>[count];
            for (int local = 0; local < count; local++) {
                int item = items[offset + local];
                tasks[local] = Task.Run(() => render(item, cancellationToken), cancellationToken);
            }
            TResult[] results = Task.WhenAll(tasks).GetAwaiter().GetResult();
            foreach (TResult result in results) {
                cancellationToken.ThrowIfCancellationRequested();
                consume(result);
            }
        }
    }

    private static async Task ForEachOrderedAsync(int[] items, int degree,
        Func<int, CancellationToken, OfficeImageExportResult> render, OfficeImageExportAsyncConsumer accept,
        CancellationToken cancellationToken) {
        for (int offset = 0; offset < items.Length; offset += Math.Max(1, degree)) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(Math.Max(1, degree), items.Length - offset);
            OfficeImageExportResult[] results;
            if (count == 1) {
                results = new[] { render(items[offset], cancellationToken) };
            } else {
                var tasks = new Task<OfficeImageExportResult>[count];
                for (int local = 0; local < count; local++) {
                    int item = items[offset + local];
                    tasks[local] = Task.Run(() => render(item, cancellationToken), cancellationToken);
                }
                results = await Task.WhenAll(tasks).ConfigureAwait(false);
            }
            foreach (OfficeImageExportResult result in results) {
                cancellationToken.ThrowIfCancellationRequested();
                await accept(result, cancellationToken).ConfigureAwait(false);
            }
        }
    }

    // Checks the JPEG 2000 header against the caller's pixel limit before the caller's codec sees the image, so an
    // oversized scan is refused without decoding it. Managed formats are checked by the renderer itself.
    private sealed class PixelLimitedCodec : IOfficeRasterImageCodec {
        private readonly IOfficeRasterImageCodec _codec;
        private readonly long _maximumPixels;

        internal PixelLimitedCodec(IOfficeRasterImageCodec codec, long maximumPixels) {
            _codec = codec;
            _maximumPixels = maximumPixels;
        }

        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            if (contentType is "image/jp2" or "image/j2c" &&
                (!OfficeJpeg2000Header.TryGetOpaqueDimensions(encodedBytes, out _, out int width, out int height) ||
                 !OfficeRasterImageDecoder.IsWithinPixelLimit(width, height, _maximumPixels))) {
                throw new NotSupportedException("The JPEG 2000 image dimensions exceed the raster limit or have an unsupported header.");
            }
            return _codec.TryDecode(encodedBytes, contentType, out image);
        }
    }

    private sealed class PdfPageRender {
        internal PdfPageRender(byte[] bytes, OfficeRasterImage? raster, int width, int height, string name, string source,
            IReadOnlyList<OfficeDiagnostic> diagnostics, IReadOnlyList<PdfRenderCapabilityDiagnostic> capabilityDiagnostics) {
            Bytes = bytes;
            Raster = raster;
            Width = width;
            Height = height;
            Name = name;
            Source = source;
            Diagnostics = diagnostics;
            CapabilityDiagnostics = capabilityDiagnostics;
        }

        internal byte[] Bytes { get; }
        internal OfficeRasterImage? Raster { get; }
        internal int Width { get; }
        internal int Height { get; }
        internal string Name { get; }
        internal string Source { get; }
        internal IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }
        internal IReadOnlyList<PdfRenderCapabilityDiagnostic> CapabilityDiagnostics { get; }

        internal OfficeImageExportResult ToResult(OfficeImageExportFormat format) =>
            OfficeImageExportResult.FromEncoder(format, Width, Height, Bytes, Name, Source, Diagnostics);
    }
}
