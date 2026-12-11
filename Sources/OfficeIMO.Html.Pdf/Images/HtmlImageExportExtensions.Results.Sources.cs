using OfficeIMO.Drawing;

using OfficeIMO.Html;

namespace OfficeIMO.Html.Pdf;

/// <summary>Exports HTML surfaces from the same paged layout and PDF scene as PDF conversion.</summary>
public static partial class HtmlImageExportExtensions {
    // Renders the surface PageSelector picks, or the first surface when it is null. Format comes from the caller so
    // image operations can pass their effective encoding; options are the caller's snapshot for this call.
    internal static OfficeImageExportResult RenderImage(this HtmlConversionDocument document, OfficeImageExportFormat format,
        HtmlRenderOptions? options, CancellationToken cancellationToken = default) {
        if (options?.PageSelector != null) {
            var images = new List<OfficeImageExportResult>(1);
            document.RenderImages(format, images.Add, options, cancellationToken);
            return RequireSingle(images);
        }
        HtmlRenderRequest request = HtmlRenderRequest.FromLegacy(
            HtmlPdfExportOptions.ForImageExport(options), MapEncoder(format), HtmlRenderPageSet.Page(0));
        HtmlRenderOptions resolved = HtmlRenderEngine.PrepareOptions(document, request);
        resolved.PageSelector = null;
        return HtmlRenderEngine.ExecuteWithDeadline(resolved, cancellationToken, operationCancellationToken => {
            HtmlRenderResult rendered = HtmlRenderEngine.ExecuteCore(document, request, resolved, operationCancellationToken);
            OfficeImageExportResult? image = null;
            HtmlRenderResultImageExtensions.ExportImagesCore(
                rendered, format, resolved, result => image = result, operationCancellationToken);
            return image ?? throw new InvalidOperationException("The selected render surface did not produce an image.");
        });
    }

    internal static async Task<OfficeImageExportResult> RenderImageAsync(this HtmlConversionDocument document,
        OfficeImageExportFormat format, HtmlRenderOptions? options, CancellationToken cancellationToken = default) {
        if (options?.PageSelector != null) {
            var images = new List<OfficeImageExportResult>(1);
            await document.RenderImagesAsync(format, (image, _) => {
                images.Add(image);
                return Task.CompletedTask;
            }, options, cancellationToken).ConfigureAwait(false);
            return RequireSingle(images);
        }
        HtmlRenderRequest request = HtmlRenderRequest.FromLegacy(
            HtmlPdfExportOptions.ForImageExport(options), MapEncoder(format), HtmlRenderPageSet.Page(0));
        HtmlRenderOptions resolved = HtmlRenderEngine.PrepareOptions(document, request);
        resolved.PageSelector = null;
        return await HtmlRenderEngine.ExecuteWithDeadlineAsync(resolved, cancellationToken, async operationCancellationToken => {
            HtmlRenderResult rendered = await HtmlRenderEngine.ExecuteCoreAsync(
                document, request, resolved, operationCancellationToken).ConfigureAwait(false);
            OfficeImageExportResult? image = null;
            HtmlRenderResultImageExtensions.ExportImagesCore(
                rendered, format, resolved, result => image = result, operationCancellationToken);
            return image ?? throw new InvalidOperationException("The selected render surface did not produce an image.");
        }).ConfigureAwait(false);
    }

    private static OfficeImageExportResult RequireSingle(List<OfficeImageExportResult> images) {
        if (images.Count != 1) {
            throw new ArgumentException("PageSelector selects " + images.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " pages, but a single image needs exactly one. Use ToImages or SaveAsImages for several pages.",
                nameof(OfficeImageExportOptions.PageSelector));
        }
        return images[0];
    }

    // Streams the surfaces PageSelector picks without retaining earlier encoded payloads.
    internal static void RenderImages(
        this HtmlConversionDocument document,
        OfficeImageExportFormat format,
        OfficeImageExportConsumer consumer,
        HtmlRenderOptions? options,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(consumer);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlRenderRequest request = HtmlRenderRequest.FromLegacy(
            HtmlPdfExportOptions.ForImageExport(options), MapEncoder(format), HtmlRenderPageSet.All());
        HtmlRenderOptions resolved = HtmlRenderEngine.PrepareOptions(document, request);
        HtmlRenderEngine.ExecuteWithDeadline(resolved, cancellationToken, operationCancellationToken => {
            HtmlRenderResult rendered = HtmlRenderEngine.ExecuteCore(document, request, resolved, operationCancellationToken);
            HtmlRenderResultImageExtensions.ExportImagesCore(
                rendered, format, resolved, consumer, operationCancellationToken);
            return true;
        });
    }

    internal static async Task RenderImagesAsync(
        this HtmlConversionDocument document,
        OfficeImageExportFormat format,
        OfficeImageExportAsyncConsumer consumer,
        HtmlRenderOptions? options,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(consumer);
        HtmlRenderRequest request = HtmlRenderRequest.FromLegacy(
            HtmlPdfExportOptions.ForImageExport(options), MapEncoder(format), HtmlRenderPageSet.All());
        HtmlRenderOptions resolved = HtmlRenderEngine.PrepareOptions(document, request);
        HtmlRenderResult? rendered = null;
        await OfficeImageExportBatchProcessor.RunAsyncWithPreflight(
            resolved,
            async operationCancellationToken => {
                rendered = await HtmlRenderEngine.ExecuteCoreAsync(document, request, resolved, operationCancellationToken).ConfigureAwait(false);
                operationCancellationToken.ThrowIfCancellationRequested();
                return HtmlRenderResultImageExtensions.ResolveSelection(rendered, resolved).Count;
            },
            async (accept, operationCancellationToken) => {
                await HtmlRenderResultImageExtensions.ExportImagesCoreAsync(
                    rendered!, format, resolved, accept, operationCancellationToken).ConfigureAwait(false);
            },
            consumer,
            cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Executes an explicit request and encodes every retained image surface.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(
        this HtmlConversionDocument document,
        HtmlRenderRequest request,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        request = request.WithOptions(HtmlPdfExportOptions.ForImageExport(request.Options));
        HtmlRenderOptions resolved = HtmlRenderEngine.PrepareOptions(document, request);
        return HtmlRenderEngine.ExecuteWithDeadline(resolved, cancellationToken, operationCancellationToken => {
            HtmlRenderResult rendered = HtmlRenderEngine.ExecuteCore(document, request, resolved, operationCancellationToken);
            var images = new List<OfficeImageExportResult>(rendered.Document.Pages.Count);
            HtmlRenderResultImageExtensions.ExportImagesCore(
                rendered, MapEncoderFormat(request.Encoder), resolved, images.Add, operationCancellationToken);
            return (IReadOnlyList<OfficeImageExportResult>)images.AsReadOnly();
        });
    }

    /// <summary>Executes an explicit request asynchronously and encodes every retained image surface.</summary>
    public static async Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(
        this HtmlConversionDocument document,
        HtmlRenderRequest request,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        request = request.WithOptions(HtmlPdfExportOptions.ForImageExport(request.Options));
        HtmlRenderOptions resolved = HtmlRenderEngine.PrepareOptions(document, request);
        return await HtmlRenderEngine.ExecuteWithDeadlineAsync(resolved, cancellationToken, async operationCancellationToken => {
            HtmlRenderResult rendered = await HtmlRenderEngine.ExecuteCoreAsync(
                document, request, resolved, operationCancellationToken).ConfigureAwait(false);
            var images = new List<OfficeImageExportResult>(rendered.Document.Pages.Count);
            HtmlRenderResultImageExtensions.ExportImagesCore(
                rendered, MapEncoderFormat(request.Encoder), resolved, images.Add, operationCancellationToken);
            return (IReadOnlyList<OfficeImageExportResult>)images.AsReadOnly();
        }).ConfigureAwait(false);
    }

    private static HtmlRenderEncoder MapEncoder(OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => HtmlRenderEncoder.Png,
        OfficeImageExportFormat.Jpeg => HtmlRenderEncoder.Jpeg,
        OfficeImageExportFormat.Tiff => HtmlRenderEncoder.Tiff,
        OfficeImageExportFormat.Webp => HtmlRenderEncoder.Webp,
        OfficeImageExportFormat.Svg => HtmlRenderEncoder.Svg,
        _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported HTML image export format.")
    };

    private static OfficeImageExportFormat MapEncoderFormat(HtmlRenderEncoder encoder) =>
        HtmlRenderResultImageExtensions.ResolveImageFormat(encoder);

}
