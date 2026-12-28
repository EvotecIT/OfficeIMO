using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    /// <summary>Lays HTML out in the frames of <see cref="HtmlRenderOptions.FlowPlacement"/> and paints each frame's part.</summary>
    /// <param name="document">Parsed HTML.</param>
    /// <param name="options">Options with the placement.</param>
    /// <param name="fonts">Settings and fonts of the document around the HTML. Fonts that the HTML needs are added.</param>
    /// <param name="images">Images prepared by earlier layouts of the same HTML.</param>
    /// <param name="prefix">Keeps tags apart from those of other HTML in the document.</param>
    /// <param name="createOutline">Whether headings become outline entries.</param>
    /// <param name="wrapResources">Reuses resources read by earlier layouts.</param>
    /// <param name="cancellationToken">Token checked during layout and painting.</param>
    internal static HtmlPdfPagedFlowLayout LayOutFlow(HtmlConversionDocument document, HtmlPdfExportOptions options,
        PdfCore.PdfCreateOptions fonts, PdfImageResourceCache images, string prefix, bool createOutline,
        Func<HtmlRenderSynchronousResourceResolver?, HtmlRenderSynchronousResourceResolver?> wrapResources, CancellationToken cancellationToken) {
        PreparedPdfRequest prepared = PrepareRequest(HtmlRenderRequest.FromLegacy(
            options, HtmlRenderEncoder.Pdf, HtmlRenderPageSet.All(), forcePrintPaged: true), options);
        var resolved = (HtmlPdfExportOptions)HtmlRenderEngine.PrepareOptions(document, prepared.Request);
        resolved.SynchronousResourceResolver = wrapResources(resolved.SynchronousResourceResolver);
        return HtmlRenderEngine.ExecuteWithDeadline(resolved, cancellationToken, token => PaintFlow(
            HtmlRenderEngine.ExecuteCore(document, prepared.Request, resolved, token).Document,
            resolved, fonts, images, prefix, createOutline, token));
    }

    private static HtmlPdfPagedFlowLayout PaintFlow(HtmlRenderDocument rendered, HtmlPdfExportOptions options,
        PdfCore.PdfCreateOptions fonts, PdfImageResourceCache images, string prefix, bool createOutline, CancellationToken cancellationToken) {
        HtmlRenderFlowPlacement placement = options.FlowPlacement!;
        HtmlDiagnosticReport diagnostics = rendered.DiagnosticReport.Clone();
        var report = new PdfCore.PdfConversionReport();
        fonts.ReportDiagnosticsTo(report, "OfficeIMO.Html.Pdf");
        images.BeginSection(report, cancellationToken);
        var mathMlFiles = new HtmlPdfMathMlFiles(options.MathMlSourceModificationDate);
        var linkTargets = new LinkTargets(rendered, fonts, report, cancellationToken);
        RegisteredWebFonts webFonts = RegisterFlowFonts(rendered, options, fonts, diagnostics, cancellationToken);

        bool tagged = fonts.TaggedStructureMode == PdfCore.PdfTaggedStructureMode.CatalogMarkers;
        ILookup<int, HtmlRenderHeading>? headings = createOutline ? rendered.Headings.ToLookup(heading => heading.PageNumber) : null;
        var fragments = new List<PdfCore.PdfPagedFlowFragment>(rendered.Pages.Count);
        for (int index = 0; index < rendered.Pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            HtmlRenderPage page = rendered.Pages[index];
            var canvas = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            if (headings != null) AddFlowOutlines(canvas, headings[page.PageNumber], prefix);
            var content = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            AddPageVisuals(content, page, webFonts, images, report, options.InteractiveFormControls, cancellationToken, mathMlFiles, linkTargets, prefix);
            if (tagged && HasCanvasContent(content.Items)) {
                canvas.Structure(PdfCore.PdfCanvasStructureRole.Division, nested => nested.AddItems(content.Items),
                    new PdfCore.PdfCanvasStructureOptions { StructureElementKey = prefix });
            } else {
                canvas.AddItems(content.Items);
            }
            double top = index == 0 ? placement.StartOffset : 0D;
            double bottom = index == rendered.Pages.Count - 1 ? placement.End : page.Height;
            fragments.Add(new PdfCore.PdfPagedFlowFragment(canvas.Items, Math.Max(0D, bottom - top) * PointsPerCssPixel));
        }

        PdfCore.PdfConversionReport findings = HtmlPdfConverterExtensions.CollectRenderDiagnostics(diagnostics, report);
        if (options.LossPolicy == OfficeLossPolicy.Fail && findings.HasLoss) {
            throw new HtmlConversionException(findings.Warnings.Select(static warning => new HtmlDiagnostic(
                warning.Converter, warning.Code, warning.Message, warning.Severity, warning.Source, lossKind: warning.LossKind)));
        }
        return new HtmlPdfPagedFlowLayout(fragments, placement.FirstPieceHeight * PointsPerCssPixel,
            HtmlRenderFlowPlacement.PaintBleed * PointsPerCssPixel, findings);
    }

    /// <summary>Adds the fonts of the HTML by name. The document keeps its own body, header and code fonts.</summary>
    private static RegisteredWebFonts RegisterFlowFonts(HtmlRenderDocument rendered, HtmlPdfExportOptions options,
        PdfCore.PdfCreateOptions fonts, HtmlDiagnosticReport diagnostics, CancellationToken cancellationToken) {
        RegisteredWebFonts webFonts = RegisterWebFonts(fonts, rendered, diagnostics, options.MaxOutlinedTextCharactersPerRun,
            options.MaxOutlinedTextPathCommands, options.TextShapingProvider, options.TextShapingLanguage, cancellationToken);
        webFonts.LossPolicy = options.LossPolicy;
        webFonts.AllowInstalledFontFaces = options.ResourcePolicy.AllowSystemFontEmbedding && options.ResourcePolicy.AllowDocumentFontEmbedding;
        if (webFonts.AllowInstalledFontFaces) {
            RegisterUsedSystemFontFamilies(fonts, rendered, new HashSet<string>(webFonts.Slots.Keys, StringComparer.OrdinalIgnoreCase),
                new HashSet<PdfCore.PdfStandardFont>(), cancellationToken);
        }
        if (ResolveTextFallbackFeatures(rendered, options.TextFallbacks) != PdfCore.PdfTextFallbackFeatures.None) {
            string text = CollectRenderedTextForFontFallbackSelection(rendered, webFonts, cancellationToken, out bool runFallbackReachable);
            if (runFallbackReachable)
                fonts.AddDefaultFontFallbacks(OfficeTextElements.Enumerate(text).Where(RequiresUnicodeFont).Distinct(StringComparer.Ordinal));
        }
        return webFonts;
    }

    private static void AddFlowOutlines(PdfCore.PdfPageCanvas canvas, IEnumerable<HtmlRenderHeading> headings, string prefix) {
        foreach (HtmlRenderHeading heading in headings) {
            canvas.Outline(heading.Text, heading.Level, Math.Max(0D, heading.Y * PointsPerCssPixel), heading.BookmarkState switch {
                HtmlRenderBookmarkState.Open => PdfCore.PdfOutlineState.Open,
                HtmlRenderBookmarkState.Closed => PdfCore.PdfOutlineState.Closed,
                _ => PdfCore.PdfOutlineState.Default
            }, documentOrder: null, prefix + "html-element:" + heading.SemanticNodeId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
    }
}
