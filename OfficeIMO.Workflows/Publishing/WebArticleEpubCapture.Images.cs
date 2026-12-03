using AngleSharp.Dom;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Reader.Web;
using System.Net.Http;

namespace OfficeIMO.Workflows;

public static partial class WebArticleEpubCapture {
    private static IReadOnlyDictionary<IElement, string?> CaptureImageNames(IElement article, CancellationToken token) {
        var names = new Dictionary<IElement, string?>();
        var captions = new Dictionary<IElement, string>();
        var context = new HtmlAccessibilitySemantics.HtmlAccessibleNameContext();
        foreach (IElement image in article.QuerySelectorAll("img")) {
            token.ThrowIfCancellationRequested();
            string? alt = image.GetAttribute("alt");
            string name = alt != null && !image.HasAttribute("aria-label") && !image.HasAttribute("aria-labelledby")
                ? alt
                : HtmlAccessibilitySemantics.GetAccessibleName(image, includeTextFallback: false, context);
            if (string.IsNullOrWhiteSpace(name)) name = alt ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(name)) {
                names.Add(image, name);
                continue;
            }
            if (HtmlAccessibilitySemantics.IsDecorativeImage(image)) {
                names.Add(image, string.Empty);
                continue;
            }
            if (image.Closest("figure") is IElement figure) {
                if (!captions.TryGetValue(figure, out string? caption)) {
                    IElement? label = figure.Children.FirstOrDefault(child => child.LocalName == "figcaption");
                    caption = label != null && !label.HasAttribute("hidden") && !HtmlAccessibilitySemantics.IsAriaHidden(label) &&
                        figure.QuerySelectorAll("img").Length == 1
                        ? HtmlAccessibilitySemantics.GetAccessibleName(label, includeTextFallback: true, context)
                        : string.Empty;
                    captions.Add(figure, caption);
                }
                name = caption;
            }
            names.Add(image, string.IsNullOrWhiteSpace(name) ? null : name);
        }
        return names;
    }

    private sealed class ArticleImages(WebArticleEpubOptions options, List<OfficeDiagnostic> diagnostics) {
        internal const int MaximumImages = 128;
        internal const long MaximumImageBytes = 5L * 1024 * 1024;
        internal const long MaximumTotalImageBytes = 32L * 1024 * 1024;
        private const long MaximumImagePixels = 32L * 1024 * 1024;
        private const int MaximumImageDiagnostics = 256;

        private readonly Dictionary<string, (HtmlResolvedResource? Resource, string? Failure)> resources = new(StringComparer.Ordinal);
        private long remainingBytes = MaximumTotalImageBytes;

        internal HtmlResolvedResource? Find(Uri uri) =>
            resources.TryGetValue(uri.AbsoluteUri, out var entry) ? entry.Resource : null;

        internal async Task<string?> CollectAsync(Uri uri, Uri pageUri, CancellationToken token) {
            if (options.HttpClient is HttpClient client && ReaderWebTransport.HasDefaultCredentials(client) &&
                !ReaderWebTransport.IsSameOrigin(pageUri, uri))
                return "A cross-origin image was omitted because the HTTP client sends default credentials.";
            if (resources.TryGetValue(uri.AbsoluteUri, out var existing)) return existing.Failure;
            if (resources.Count >= MaximumImages || remainingBytes <= 1) return "The collection reached its image budget.";
            try {
                using ReaderWebDownload image = await ReaderWebTransport.DownloadCaptureAsync(
                    uri, Math.Min(remainingBytes - 1, MaximumImageBytes), options.Web, options.HttpClient, token,
                    count => remainingBytes -= count).ConfigureAwait(false);
                byte[] bytes = image.Content.ToArray();
                if (!OfficeImageReader.TryIdentifyByContent(bytes, null, token, out OfficeImageInfo info))
                    return Reject("The image format could not be identified.");
                if (info.Width <= 2 || info.Height <= 2) return Reject("A tracking pixel or tiny image was omitted.");
                string? type = info.Format switch {
                    OfficeImageFormat.Png => "image/png",
                    OfficeImageFormat.Jpeg => "image/jpeg",
                    OfficeImageFormat.Gif => "image/gif",
                    _ => null
                };
                if (type == null || (long)info.Width * info.Height > MaximumImagePixels ||
                    !OfficeImageReader.TryValidateContent(bytes, null, token, out _))
                    return Reject("The image was unsupported, oversized or invalid.");
                resources.Add(uri.AbsoluteUri, (HtmlResolvedResource.FromOwnedBytes(bytes, type), null));
                return null;
            } catch (Exception error) when (error is ReaderWebPolicyException or HttpRequestException or IOException or TimeoutException ||
                error is OperationCanceledException && !token.IsCancellationRequested) {
                // Transport errors can contain private host resolution details or unredacted query values.
                return Reject(error is ReaderWebPolicyException ? "Reader Web rejected the image URL or redirect." :
                    error is TimeoutException or OperationCanceledException ? "The image download timed out." :
                    "The image download failed or exceeded its byte limit.");
            }

            string Reject(string reason) {
                resources.Add(uri.AbsoluteUri, (null, reason));
                return reason;
            }
        }

        internal void Skip(Uri location, string message, bool omission = true) {
            bool atLimit = diagnostics.Count >= MaximumImageDiagnostics;
            if (atLimit && (!omission || diagnostics[diagnostics.Count - 1].LossKind != OfficeConversionLossKind.None)) return;
            var diagnostic = new OfficeDiagnostic("WEB_EPUB_RESOURCE_SKIPPED",
                omission ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information,
                diagnostics.Count >= MaximumImageDiagnostics - 1 ? "Further skipped resource diagnostics were suppressed." : message,
                AttributionUri(location, options.Web.IncludeQueryInMetadata).AbsoluteUri,
                "OfficeIMO.Workflows", omission ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.None);
            if (atLimit) diagnostics[diagnostics.Count - 1] = diagnostic;
            else diagnostics.Add(diagnostic);
        }
    }
}
