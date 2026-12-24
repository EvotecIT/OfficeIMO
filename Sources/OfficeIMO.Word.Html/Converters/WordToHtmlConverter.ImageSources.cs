using OfficeIMO.Html;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // An image source must load in a reader's browser: web and relative URLs, or data the caller
        // supplies. A file: or drive path names the author's disk, and a script URL never loads.
        private static readonly HtmlUrlPolicy ExportImageSourcePolicy = CreateExportImageSourcePolicy();

        private static HtmlUrlPolicy CreateExportImageSourcePolicy() {
            HtmlUrlPolicy policy = HtmlUrlPolicy.CreateWebResourceProfile();
            policy.AllowDataUrls = true;
            policy.AllowedUrlSchemes.Add("data");
            return policy;
        }

        /// <summary>
        /// Decides the <c>src</c> of a linked image, or of a stored image that <see cref="WordHtmlExportOptions.ImageSourceResolver"/>
        /// maps to a URL. Returns false when the image follows <see cref="WordHtmlExportOptions.ImageExportMode"/>.
        /// Returns true with a null source when the image has no source a reader can load; the image
        /// then keeps its size and alternative text without one.
        /// </summary>
        private static bool TryGetLinkedImageSource(WordImage image, WordHtmlExportOptions options, out string? source) {
            source = null;
            if (image.IsExternal) {
                string? target = image.ExternalUri?.OriginalString;
                if (!string.IsNullOrEmpty(target) && HtmlUrlPolicyEvaluator.IsAllowed(target, ExportImageSourcePolicy)) {
                    source = target;
                } else {
                    AddExportDiagnostic(options, "unsafe-image-source-dropped",
                        "A linked image's target is not a web or relative URL, so the image was written without a source.",
                        OfficeConversionLossKind.Omission);
                }
                return true;
            }

            if (options.ImageSourceResolver != null) {
                string? resolved = null;
                try {
                    resolved = options.ImageSourceResolver(image);
                } catch (Exception exception) when (exception is not OutOfMemoryException) {
                    AddExportDiagnostic(options, "image-source-resolver-failed",
                        "ImageSourceResolver threw " + exception.GetType().Name + ", so the image source was not mapped.",
                        OfficeConversionLossKind.Omission);
                }
                if (!string.IsNullOrEmpty(resolved)) {
                    if (HtmlUrlPolicyEvaluator.IsAllowed(resolved, ExportImageSourcePolicy)) {
                        source = resolved;
                        return true;
                    }
                    AddExportDiagnostic(options, "unsafe-image-source-dropped",
                        "ImageSourceResolver returned a URL that is not a web, relative or data URL, so it was not used.",
                        OfficeConversionLossKind.Omission);
                }
            }

            if (!image.HasContent) {
                AddExportDiagnostic(options, "word-image-missing",
                    "The document refers to an image that it does not contain, so the image was written without a source.",
                    OfficeConversionLossKind.Omission);
                return true;
            }

            return false;
        }
    }
}
