namespace OfficeIMO.Html.Pdf;

/// <summary>Renders bounded ZIP site bundles through the existing HTML/PDF request and resource owners.</summary>
public static class HtmlSiteBundlePdfExtensions {
    /// <summary>Converts the bundle's HTML entry page to a PDF model, reading its resources from the archive snapshot.</summary>
    /// <remarks>Embedded resources require <c>ResourcePolicy.AllowEmbeddedPackageResources</c>; host reads stay controlled
    /// separately, and local or remote access is never enabled implicitly.</remarks>
    public static OfficeIMO.Pdf.PdfDocument ToPdf(this HtmlSiteBundle bundle, HtmlPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bundle);
        return bundle.HtmlDocument.ToPdf(PrepareOptions(bundle, options), cancellationToken);
    }

    /// <summary>Asynchronously converts the bundle's HTML entry page to a PDF model and returns it with its report.</summary>
    public static Task<OfficeConversionResult<OfficeIMO.Pdf.PdfDocument>> ToPdfAsync(this HtmlSiteBundle bundle,
        HtmlPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bundle);
        return bundle.HtmlDocument.ToPdfAsync(PrepareOptions(bundle, options), cancellationToken);
    }

    // Explicit request form kept for renderer tests.
    internal static HtmlPdfRenderRequestResult RenderPdf(this HtmlSiteBundle bundle,
        HtmlRenderRequest request, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bundle);
        ArgumentNullException.ThrowIfNull(request);
        return bundle.HtmlDocument.RenderPdf(Prepare(bundle, request), cancellationToken);
    }

    internal static Task<HtmlPdfRenderRequestResult> RenderPdfAsync(this HtmlSiteBundle bundle,
        HtmlRenderRequest request, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bundle);
        ArgumentNullException.ThrowIfNull(request);
        return bundle.HtmlDocument.RenderPdfAsync(Prepare(bundle, request), cancellationToken);
    }

    private static HtmlPdfExportOptions PrepareOptions(HtmlSiteBundle bundle, HtmlPdfExportOptions? source) {
        var options = source?.Clone() ?? new HtmlPdfExportOptions();
        options.BaseUri ??= bundle.BaseUri;
        options.EmbeddedPackageHostResourceUrlPolicy = options.GetResourceUrlPolicy().Clone();
        options.EmbeddedPackageResourceResolver = options.ResourcePolicy.AllowEmbeddedPackageResources
            ? bundle.CreateResourceResolver()
            : null;
        // Sync rendering uses the same immutable archive bytes. Do not carry a host
        // synchronous resolver through the embedded-resource policy boundary.
        options.SynchronousResourceResolver = options.ResourcePolicy.AllowEmbeddedPackageResources
            ? bundle.TryResolveResource
            : null;
        return options;
    }

    // Image requests carrying PDF options use the same embedded-package policy boundary.
    internal static HtmlRenderRequest Prepare(HtmlSiteBundle bundle, HtmlRenderRequest request) =>
        request.WithOptions(PrepareOptions(bundle, new HtmlPdfExportOptions(request.Options)));
}
