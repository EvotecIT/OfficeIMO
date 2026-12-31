namespace OfficeIMO.Pdf.Ocr;

internal static partial class PdfOcr {
    // An A4 page at 300 DPI. More pixels take time and memory and read no better.
    private const double MaximumScanPixels = 8_700_000D;
    // A smaller picture on a page of text says nothing about the size of the text to recognize.
    private const double MinimumScanShare = 1D / 3D;

    /// <summary>Encodes a prepared picture with the DPI it has on the page. An engine takes the size of the text from it.</summary>
    private static byte[] EncodePreparedPng(OfficeIMO.Drawing.OfficeRasterImage image, double widthInPoints, double heightInPoints,
        PdfOcrMergeOptions options, CancellationToken token) =>
        OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(image, OfficeImageExportFormat.Png, new OfficeIMO.Drawing.OfficeRasterEncodingOptions {
            Png = { DpiX = GetDpi(image.Width, widthInPoints), DpiY = GetDpi(image.Height, heightInPoints) }
        }, options.MaxRenderedBytesPerPage, token);

    // Files can state any size for a page, which no image format could store as its resolution.
    private static double GetDpi(int pixels, double points) => Math.Min(4800D, Math.Max(1D, pixels * 72D / points));

    /// <summary>The settings that every rendering for recognition or its review shares.</summary>
    internal static PdfImageExportOptions CreateRenderOptions(PdfReadPage page, PdfOcrMergeOptions options, CancellationToken token) => new() {
        Format = OfficeImageExportFormat.Png,
        Scale = GetRenderDpi(page, options, token) / 96D,
        ImageCodec = options.ImageCodec,
        MaxRasterPixels = options.MaxPixelsPerPage, RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw,
        MaxOutputBytesPerPage = options.MaxRenderedBytesPerPage,
        MaxDiagnosticsPerPage = options.MaxDiagnosticsPerPage,
        MaxDiagnosticCharactersPerPage = options.MaxDiagnosticCharactersPerPage
    };

    /// <summary>
    /// Returns the DPI from the options or, when none was set, that of the images that fill the page. Text in a scan is lost
    /// when the page is rendered with fewer pixels than the scan has.
    /// </summary>
    internal static double GetRenderDpi(PdfReadPage page, PdfOcrMergeOptions options, CancellationToken token) {
        if (!options.UsesScanResolution) return options.Dpi;
        (double width, double height) = page.GetInteractionPageSize();
        double area = width * height, unit = page.GetVisualMapping().UserUnit;
        if (!(area > 0D) || double.IsInfinity(area)) return options.Dpi;
        // A scan can be stored in strips, and as a sharp layer of text above a coarse one of the paper.
        double scanDpi = page.GetImagePlacements(0, token)
            .Where(static image => image.EffectiveDpiX > 0D && image.EffectiveDpiY > 0D)
            .GroupBy(static image => Math.Round(Math.Min(image.EffectiveDpiX!.Value, image.EffectiveDpiY!.Value) / 10D))
            .Where(group => group.Sum(static image => Math.Abs(image.Width * image.Height)) * unit * unit >= area * MinimumScanShare)
            .Select(group => group.Max(static image => Math.Min(image.EffectiveDpiX!.Value, image.EffectiveDpiY!.Value)))
            .DefaultIfEmpty(0D).Max();
        double pixels = Math.Min(MaximumScanPixels, options.MaxPixelsPerPage);
        if (options.ScanProcessing is not null) pixels = Math.Min(pixels, options.ScanProcessing.MaxPixels);
        return Math.Max(options.Dpi, Math.Min(scanDpi, 72D * Math.Sqrt(pixels * 0.99D / area)));
    }
}
