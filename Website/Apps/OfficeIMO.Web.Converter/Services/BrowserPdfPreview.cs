using System.Globalization;
using System.Diagnostics;
using OfficeIMO.Drawing;
using OfficeIMO.Drawing.HarfBuzz;
using OfficeIMO.Pdf;

namespace OfficeIMO.Web.Converter.Services;

/// <summary>Renders one bounded output page through the same PDF engine used by browser tools.</summary>
internal sealed class BrowserPdfPreview {
    private readonly PdfDocument _document;
    private readonly bool _canExtractContent;
    private readonly Lazy<OfficeFontFaceCollection> _fonts = new(BrowserPortablePdfProfile.CreateDrawingFonts);

    internal BrowserPdfPreview(byte[] bytes, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        TimeSpan timeout = TimeSpan.FromSeconds(15);
        var elapsed = Stopwatch.StartNew();
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(timeout);
        deadline.Token.ThrowIfCancellationRequested();
        PdfLoadOptions options = BrowserPdfPolicy.CreateReadOptions(maximumInputBytes: BrowserPdfPolicy.MaxOutputBytes);
        using var input = new MemoryStream(bytes, writable: false);
        _document = PdfDocument.Load(input, options);
        PdfDocumentViewInfo geometry = _document.InspectGeometryForViewing(cancellationToken: deadline.Token);
        cancellationToken.ThrowIfCancellationRequested();
        // Browser timers cannot fire during synchronous WASM work; check elapsed time as well.
        if (elapsed.Elapsed >= timeout) throw new OfficeImageExportTimeoutException(timeout);
        deadline.Token.ThrowIfCancellationRequested();
        PageCount = geometry.PageCount;
        _canExtractContent = geometry.CanExtractContent;
        if (PageCount == 0) throw new InvalidDataException("The output has no pages to preview.");
    }

    internal int PageCount { get; }

    internal PdfPageRenderResult Render(int pageNumber, CancellationToken cancellationToken = default) =>
        Render(pageNumber, 1280, cancellationToken);

    /// <summary>Renders one page with its longest side capped at <paramref name="maximumDimension"/> pixels (thumbnails use a small cap).</summary>
    internal PdfPageRenderResult Render(int pageNumber, int maximumDimension, CancellationToken cancellationToken = default) {
        if (pageNumber < 1 || pageNumber > PageCount) throw new ArgumentOutOfRangeException(nameof(pageNumber));
        maximumDimension = Math.Clamp(maximumDimension, 64, 1280);
        cancellationToken.ThrowIfCancellationRequested();
        var options = new PdfImageExportOptions {
            Format = global::OfficeIMO.Drawing.OfficeImageExportFormat.Png,
            Scale = maximumDimension >= 1280 ? 1.125D : 0.75D,
            PageSelector = OfficePageSelector.Parse(pageNumber.ToString(CultureInfo.InvariantCulture)),
            MaxOutputWidth = maximumDimension,
            MaxOutputHeight = maximumDimension,
            MaxOutputs = 1,
            MaxRasterPixels = 2_000_000,
            MaxOutputBytesPerPage = 8 * 1024 * 1024,
            MaxOutputBytes = 8 * 1024 * 1024,
            RenderTimeout = TimeSpan.FromSeconds(15),
            ContinueOnError = true
        };
        // Pages that restrict content copying render from pixels only, without caller fonts or shaping.
        if (_canExtractContent) {
            options.Fonts = _fonts.Value;
            options.TextShapingProvider = OfficeHarfBuzzTextShapingProvider.Instance;
        }
        return _document.Render.Pages(options, cancellationToken).Single();
    }
}
