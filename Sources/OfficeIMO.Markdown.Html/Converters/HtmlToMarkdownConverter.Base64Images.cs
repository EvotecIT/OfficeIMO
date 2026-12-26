using AngleSharp.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Markdown.Html;

internal sealed partial class HtmlToMarkdownConverter {
    private static bool TryApplyBase64ImageHandling(ref string source, ConversionContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        string originalSource = source;
        if (!HtmlImageDataUri.TryParse(source, out var dataUri) || !dataUri.IsBase64) {
            return true;
        }

        switch (context.Options.ImageExportMode) {
            case OfficeImageExportMode.Files:
                if (context.SavedBase64ImagesBySource.TryGetValue(originalSource, out string? savedPath)) {
                    source = savedPath;
                    return source.Length > 0;
                }

                if (!dataUri.TryDecodeBytes(out byte[] bytes)) {
                    source = string.Empty;
                    return false;
                }

                source = EncodeMarkdownUrlWhitespace(SaveBase64Image(bytes, dataUri.MediaType, context));
                if (source.Length > 0) {
                    context.SavedBase64ImagesBySource[originalSource] = source;
                }

                return source.Length > 0;
            case OfficeImageExportMode.None:
                source = string.Empty;
                return false;
            default:
                return true;
        }
    }

    /// <summary>
    /// Reports an image or picture that is left out because its embedded data can't be decoded. Call it once every source, the
    /// noscript fallback included, has failed.
    /// </summary>
    private static void ReportBrokenImage(IElement element, ConversionContext context) {
        if (context.Options.ImageExportMode != OfficeImageExportMode.Files
            || !HasBrokenImageData(element, context)
            || !context.ReportedBrokenImages.Add(element)) return;
        // A figure tries the image of a failed picture again; both are one omission.
        if (HasEffectiveTagName(element, context, "PICTURE") && FindFirstDescendantByEffectiveTagName(element, context, "IMG") is { } image)
            context.ReportedBrokenImages.Add(image);
        context.Diagnostics.Add(new HtmlDiagnostic(
            "OfficeIMO.Markdown.Html",
            HtmlConversionDiagnosticCodes.ResourceDecodeFailed,
            "An embedded image was left out because its data could not be decoded.",
            OfficeDiagnosticSeverity.Warning,
            source: !string.IsNullOrEmpty(element.Id) ? "#" + element.Id : "img",
            lossKind: OfficeConversionLossKind.Omission));
    }

    private static bool HasBrokenImageData(IElement element, ConversionContext context) {
        IEnumerable<string> sources = ResolveImageSourceCandidates(element, context);
        if (HasEffectiveTagName(element, context, "PICTURE")) {
            sources = ResolvePictureSourceCandidates(element, context);
            if (FindFirstDescendantByEffectiveTagName(element, context, "IMG") is { } image && HasBrokenImageData(image, context)) return true;
        }

        if (sources.Any(source => HtmlImageDataUri.TryParse(source, out var dataUri) && dataUri.IsBase64 && !dataUri.TryDecodeBytes(out _))) return true;
        if (!TryResolveAssociatedNoscriptMediaElement(element, context, out var fallback) || ReferenceEquals(fallback, element)) return false;
        // As when the fallback is converted: a fallback has no fallback of its own.
        context.ProcessingNewlyParsedMedia = true;
        try {
            return HasBrokenImageData(fallback, context);
        } finally {
            context.ProcessingNewlyParsedMedia = false;
        }
    }

    private static bool IsBase64ImageDataUri(string? source) {
        return HtmlImageDataUri.TryParse(source, out var dataUri) && dataUri.IsBase64;
    }

    private static string SaveBase64Image(byte[] bytes, string mimeType, ConversionContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        string directory = Path.GetFullPath(context.Options.ImageDirectory!);
        int index = context.SavedBase64ImageCount++;
        string requestedFileName = context.Options.ImageFileNameGenerator?.Invoke(index, mimeType) ?? "image_" + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
        context.CancellationToken.ThrowIfCancellationRequested();
        string fileName = SanitizeBase64ImageFileName(requestedFileName, GetImageExtension(mimeType), index);
        string path = Path.Combine(directory, fileName);
        Directory.CreateDirectory(directory);
        string written = WriteBase64ImageFile(path, bytes, context.CancellationToken);
        context.Options.ImageFiles?.Add(written, bytes.LongLength);
        return written;
    }

    private static string WriteBase64ImageFile(string path, byte[] bytes, System.Threading.CancellationToken cancellationToken) {
        string directory = Path.GetDirectoryName(path) ?? string.Empty;
        string name = Path.GetFileNameWithoutExtension(path);
        string extension = Path.GetExtension(path);
        for (int attempt = 0; attempt < int.MaxValue; attempt++) {
            cancellationToken.ThrowIfCancellationRequested();
            string candidate = attempt == 0
                ? path
                : Path.Combine(directory, name + "-" + attempt.ToString(System.Globalization.CultureInfo.InvariantCulture) + extension);
            bool created = false;
            try {
                using var stream = new FileStream(candidate, FileMode.CreateNew, FileAccess.Write);
                created = true;
                cancellationToken.ThrowIfCancellationRequested();
                stream.Write(bytes, 0, bytes.Length);
                cancellationToken.ThrowIfCancellationRequested();
                return candidate;
            } catch (OperationCanceledException cancelled) {
                if (created) {
                    try { File.Delete(candidate); }
                    catch (Exception cleanupError) when (cleanupError is IOException || cleanupError is UnauthorizedAccessException) {
                        throw new OperationCanceledException("HTML conversion was cancelled, and its decoded image could not be removed.", cleanupError, cancelled.CancellationToken);
                    }
                }
                throw;
            } catch (IOException) when (!created && File.Exists(candidate)) {
                continue;
            }
        }

        throw new IOException("Unable to create a unique file name for the decoded base64 image.");
    }

    private static string SanitizeBase64ImageFileName(string? fileName, string extension, int index) {
        string value = string.IsNullOrWhiteSpace(fileName)
            ? "image_" + index.ToString(System.Globalization.CultureInfo.InvariantCulture)
            : fileName!.Trim();

        foreach (char invalid in Path.GetInvalidFileNameChars()) {
            value = value.Replace(invalid, '_');
        }

        if (value.Length == 0) {
            value = "image_" + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        return Path.HasExtension(value)
            ? value
            : value + extension;
    }

    private static string GetImageExtension(string mimeType) {
        return HtmlImageDataUri.GetFileExtension(mimeType);
    }
}
