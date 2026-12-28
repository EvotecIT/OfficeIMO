using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

/// <summary>HTML that a PDF document places between its other content, laid out for each width and place it gets.</summary>
internal sealed class HtmlPdfPagedFlow : PdfCore.PdfPagedFlow {
    // Measuring and the passes that resolve page numbers ask for the same few layouts again.
    private const int MaximumRetainedLayouts = 8;

    private readonly HtmlConversionDocument _document;
    private readonly HtmlPdfExportOptions _options;
    // The document's fonts as they are when it is written, with those that the HTML adds.
    private readonly PdfCore.PdfCreateOptions _fonts;
    private readonly bool _createOutline;
    private readonly string _prefix;
    private readonly bool _refusesLoss;
    private readonly HtmlPdfRenderedConverter.PdfImageResourceCache _images;
    private readonly Dictionary<(Uri Uri, HtmlResourceKind Kind), HtmlResolvedResource?> _resources = new();
    private readonly List<(double StartOffset, PdfCore.PdfPagedFlowFrame[] Frames, int Repeating, HtmlPdfPagedFlowLayout Layout)> _layouts = new();
    private readonly object _gate = new();

    /// <param name="document">Parsed HTML.</param>
    /// <param name="options">Options of the caller; page settings are not used.</param>
    /// <param name="host">Settings and fonts of the page that gets the content.</param>
    /// <param name="number">Number of this content in the PDF document.</param>
    internal HtmlPdfPagedFlow(HtmlConversionDocument document, HtmlPdfExportOptions? options, PdfCore.PdfCreateOptions host, int number) {
        _document = document;
        _options = (options ?? new HtmlPdfExportOptions()).Clone();
        _prefix = "html-" + number.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":";
        _createOutline = host.CreateOutlineFromHeadings;
        _options.PdfOptions = CreateHostOptions(_options.PdfOptions, host);
        _fonts = _options.PdfOptions.Clone();
        _fonts.ApplyDefaultFontEmbedding();
        _options.TextShapingProvider = host.TextShapingProvider;
        _options.NamedDestinationPrefix = _prefix;
        _options.HonorCssPageRules = false;
        _options.AutoFitWidePrintContent = false;
        _options.PrintLayoutWidthCssPixels = null;
        _options.Profile = null;
        _options.PageSet = null;
        double pageHeight = Math.Max(1D, (host.PageHeight - host.MarginTop - host.MarginBottom).ToPoints());
        double pageWidth = Math.Max(1D, (host.PageWidth - host.MarginLeft - host.MarginRight).ToPoints());
        var page = new[] { new PdfCore.PdfPagedFlowFrame(pageWidth, pageHeight) };
        // Settings of the page are not used here, so they are not checked either.
        _options.FlowPlacement = CreatePlacement(0D, page, 1);
        _options.Validate();
        _images = new HtmlPdfRenderedConverter.PdfImageResourceCache(_options);
        // Laying out once at full page width finds the fonts and reports what the HTML cannot keep.
        var first = (HtmlPdfPagedFlowLayout)Layout(0D, page, 1, CancellationToken.None);
        Report = first.Report;
        // Later layouts can be mere measurements, so only what the layout that is used loses counts.
        _refusesLoss = _options.LossPolicy == OfficeLossPolicy.Fail;
        _options.LossPolicy = OfficeLossPolicy.Report;
        PreflightItems = first.Fragments.SelectMany(fragment => fragment.Items).ToArray();
        AddFontsTo(host);
    }

    /// <summary>What the conversion found at full page width.</summary>
    internal PdfCore.PdfConversionReport Report { get; }

    internal override IReadOnlyList<PdfCore.PdfCanvasItem> PreflightItems { get; }

    internal override void AddFontsTo(PdfCore.PdfCreateOptions options) {
        lock (_gate) _fonts.AddMissingNamedFontFamiliesTo(options);
    }

    internal override PdfCore.PdfPagedFlowLayout Layout(double startOffset, IReadOnlyList<PdfCore.PdfPagedFlowFrame> frames, int repeating,
        CancellationToken cancellationToken) {
        lock (_gate) {
            foreach (var known in _layouts) {
                if (known.StartOffset == startOffset && known.Repeating == repeating && known.Frames.SequenceEqual(frames)) return known.Layout;
            }
            HtmlRenderFlowPlacement placement = CreatePlacement(startOffset, frames, repeating);
            HtmlPdfExportOptions options = _options.Clone();
            options.FlowPlacement = placement;
            options.CssMediaWidthOverride = placement.FrameWidth(1);
            options.CssMediaHeightOverride = placement.FrameHeight(1);
            // Findings belong to this content first; AddDiagnostics hands them to the output that uses the layout.
            using var isolated = new PdfCore.PdfOutputDiagnosticScope(collects: false);
            HtmlPdfPagedFlowLayout layout = HtmlPdfRenderedConverter.LayOutFlow(_document, options, _fonts, _images,
                _prefix, _createOutline, ReuseResources, cancellationToken);
            if (_layouts.Count == MaximumRetainedLayouts) _layouts.RemoveAt(0);
            _layouts.Add((startOffset, frames.ToArray(), repeating, layout));
            return layout;
        }
    }

    internal override void AddDiagnostics(PdfCore.PdfPagedFlowLayout layout, PdfCore.PdfCreateOptions options) {
        // Without a stricter loss policy for this content, its findings are reported and do not refuse a save.
        foreach (PdfCore.PdfConversionWarning warning in ((HtmlPdfPagedFlowLayout)layout).Report.Warnings)
            options.AddContentDiagnostic(new PdfCore.PdfConversionWarning(warning.Converter, warning.Code, warning.Source,
                warning.Message, warning.Severity, _refusesLoss ? warning.LossKind : OfficeConversionLossKind.None, details: warning.Details));
    }

    private static HtmlRenderFlowPlacement CreatePlacement(double startOffset, IReadOnlyList<PdfCore.PdfPagedFlowFrame> frames, int repeating) =>
        new(ToCss(startOffset), frames.Select(frame => (ToCss(frame.Width), ToCss(frame.Height))).ToArray(), repeating);

    private static double ToCss(double points) => points / HtmlPdfRenderedConverter.PointsPerCssPixel;

    /// <summary>The document's settings with the resource policy and fallback groups that apply to the HTML.</summary>
    private static PdfCore.PdfCreateOptions CreateHostOptions(PdfCore.PdfCreateOptions requested, PdfCore.PdfCreateOptions host) {
        PdfCore.PdfCreateOptions settings = host.Clone();
        settings.FontFamily = null;
        // Access to files that the document has for its own content is not passed on to the HTML.
        settings.ResourcePolicy = requested.ResourcePolicy;
        if (requested.TextFallbacks != PdfCore.PdfTextFallbackFeatures.Default) settings.TextFallbacks = requested.TextFallbacks;
        settings.SubstituteUncoveredText = false;
        settings.ReportsMissingFontFeatures = false;
        return settings;
    }

    /// <summary>Reads each file and package resource once, although the content is laid out several times.</summary>
    private HtmlRenderSynchronousResourceResolver? ReuseResources(HtmlRenderSynchronousResourceResolver? resolver) {
        if (resolver == null) return null;
        return (HtmlRenderResourceRequest request, CancellationToken cancellationToken, out HtmlResolvedResource? resource) => {
            if (!_resources.TryGetValue((request.Uri, request.Kind), out resource)) {
                bool handled = resolver(request, cancellationToken, out resource);
                if (!handled) return false;
                _resources.Add((request.Uri, request.Kind), resource);
            }
            return true;
        };
    }
}

/// <summary>A layout with what it could not keep.</summary>
internal sealed record HtmlPdfPagedFlowLayout(IReadOnlyList<PdfCore.PdfPagedFlowFragment> Fragments, double FirstPieceHeight, double ItemsLeft,
    PdfCore.PdfConversionReport Report) : PdfCore.PdfPagedFlowLayout(Fragments, FirstPieceHeight, ItemsLeft);
