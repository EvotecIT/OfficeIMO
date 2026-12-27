using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PdfTextRun = OfficeIMO.Pdf.PdfTextRun;
using OfficeIMO.Pdf;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Markdown.Pdf;

// First-party Markdown to PDF conversion helpers.
public static partial class MarkdownPdfConverterExtensions {
    private static void RenderImageBlock(PdfCore.PdfDocument pdf, ImageBlock image, MarkdownPdfExportOptions options, MarkdownPdfStyle visualTheme) {
        if (!TryReadImageBytes(image.Path, options, out byte[] bytes, out string sourceName, out string warningCode, out string warningMessage)) {
            AddWarning(options, warningCode, image.Path, warningMessage);
            RenderImagePlaceholder(pdf, image.PlainAltText ?? image.AltText ?? image.Path, visualTheme);
            return;
        }

        RenderImageFigure(
            pdf,
            bytes,
            sourceName,
            image.Width?.ToPoints(),
            image.Height?.ToPoints(),
            image.PlainAltText ?? image.AltText,
            image.Caption,
            NormalizeAbsoluteLink(image.Hyperlink),
            image.LinkTitle ?? image.PlainAltText ?? image.AltText,
            options,
            visualTheme);
    }

    private static bool TryRenderImageOnlyParagraph(PdfCore.PdfDocument pdf, InlineSequence inlines, MarkdownPdfExportOptions options, MarkdownPdfStyle visualTheme) {
        if (inlines.Nodes.Count != 1) {
            return false;
        }

        if (inlines.Nodes[0] is ImageInline image) {
            RenderInlineImageFigure(pdf, image.Src, image.PlainAltText.Length == 0 ? image.AltText : image.PlainAltText, image.Title, linkUrl: null, linkTitle: null, options, visualTheme);
            return true;
        }

        if (inlines.Nodes[0] is ImageLinkInline imageLink) {
            RenderInlineImageFigure(pdf, imageLink.ImageUrl, imageLink.PlainAltText.Length == 0 ? imageLink.AltText : imageLink.PlainAltText, imageLink.Title, imageLink.Hyperlink, imageLink.LinkTitle, options, visualTheme);
            return true;
        }

        return false;
    }

    private static void RenderInlineImageFigure(
        PdfCore.PdfDocument pdf,
        string source,
        string? altText,
        string? title,
        string? linkUrl,
        string? linkTitle,
        MarkdownPdfExportOptions options,
        MarkdownPdfStyle visualTheme) {
        if (!TryReadImageBytes(source, options, out byte[] bytes, out string sourceName, out string warningCode, out string warningMessage)) {
            AddWarning(options, warningCode, source, warningMessage);
            RenderImagePlaceholder(pdf, altText ?? source, visualTheme);
            return;
        }

        RenderImageFigure(
            pdf,
            bytes,
            sourceName,
            widthHint: null,
            heightHint: null,
            altText,
            caption: null,
            linkUri: NormalizeAbsoluteLink(linkUrl),
            linkContents: linkTitle ?? altText,
            options,
            visualTheme);
    }

    private static void RenderImageFigure(
        PdfCore.PdfDocument pdf,
        byte[] bytes,
        string sourceName,
        double? widthHint,
        double? heightHint,
        string? altText,
        string? caption,
        string? linkUri,
        string? linkContents,
        MarkdownPdfExportOptions options,
        MarkdownPdfStyle visualTheme) {
        if (IsSvgImage(bytes, sourceName)) {
            RenderSvgFigure(pdf, bytes, sourceName, altText, caption, linkUri, linkContents, options, visualTheme);
            return;
        }

        if (!PdfCore.PdfDocument.TryPrepareImageKeepingSvg(
                bytes,
                default,
                out byte[] preparedBytes,
                out OfficeImageInfo? info,
                out string? unsupportedReason)) {
            AddWarning(options, "unsupported-image", sourceName, "The Markdown image bytes are not supported by the PDF image renderer. " + unsupportedReason);
            RenderImagePlaceholder(pdf, altText ?? sourceName, visualTheme);
            return;
        }

        double width = widthHint ?? GetImageWidthPoints(info, options);
        double height = heightHint ?? GetImageHeightPoints(info, width, options);
        MarkdownPdfFigureStyle figureStyle = visualTheme.FigureStyleSnapshot;
        PdfCore.PdfImageStyle imageStyle = CreateConverterImageStyle(figureStyle, altText);
        if (options.PaginateFigures && !string.IsNullOrWhiteSpace(caption)) imageStyle.KeepWithNext = true;
        string? normalizedLinkContents = linkUri == null || string.IsNullOrWhiteSpace(linkContents) ? null : linkContents;

        pdf.Image(preparedBytes, width, height, alignment: null, clipPath: null, fit: null, spacingBefore: null, spacingAfter: null, style: imageStyle, linkUri: linkUri, linkContents: normalizedLinkContents);
        RenderCaption(pdf, caption, figureStyle);
    }

    private static bool IsSvgImage(byte[] bytes, string sourceName) {
        if (sourceName.EndsWith(".svg", StringComparison.OrdinalIgnoreCase)) return true;
        int length = Math.Min(bytes.Length, 512);
        string head = Encoding.UTF8.GetString(bytes, 0, length);
        return head.IndexOf("<svg", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    // SVG images, such as diagrams rendered from Mermaid fences, are imported into vector drawing scenes rather than rasterized.
    private static void RenderSvgFigure(
        PdfCore.PdfDocument pdf,
        byte[] bytes,
        string sourceName,
        string? altText,
        string? caption,
        string? linkUri,
        string? linkContents,
        MarkdownPdfExportOptions options,
        MarkdownPdfStyle visualTheme) {
        var readerOptions = new OfficeSvgDrawingReaderOptions { CancellationToken = options.CancellationToken };
        if (!OfficeSvgDrawingReader.TryRead(bytes, out OfficeDrawing? drawing, readerOptions) || drawing == null ||
            drawing.Width <= 0D || drawing.Height <= 0D || drawing.Elements.Count == 0) {
            AddWarning(options, "unsupported-image", sourceName, "The Markdown SVG image could not be read as a drawing scene.");
            RenderImagePlaceholder(pdf, altText ?? sourceName, visualTheme);
            return;
        }

        MarkdownPdfFigureStyle figureStyle = visualTheme.FigureStyleSnapshot;
        PdfCore.PdfDrawingStyle drawingStyle = figureStyle.DrawingStyleSnapshot;
        drawingStyle.ConstrainToContentWidth = true;
        if (options.PaginateFigures) {
            drawingStyle.KeepWithNext |= !string.IsNullOrWhiteSpace(caption);
            drawing = FitSvgFigureToPageHeight(drawing, drawingStyle, pdf.Options);
        }
        drawingStyle.Decorative = string.IsNullOrWhiteSpace(altText);
        if (!drawingStyle.Decorative) drawingStyle.AltText = altText;
        pdf.Drawing(drawing, style: drawingStyle, linkUri: linkUri, linkContents: linkUri == null || string.IsNullOrWhiteSpace(linkContents) ? null : linkContents);
        RenderCaption(pdf, caption, figureStyle);
    }

    private static OfficeDrawing FitSvgFigureToPageHeight(OfficeDrawing drawing, PdfCore.PdfDrawingStyle style,
        PdfCore.PdfCreateOptions options) {
        double height = options.PageHeight.ToPoints() - options.MarginTop.ToPoints() - options.MarginBottom.ToPoints()
            - style.SpacingBefore.ToPoints() - style.SpacingAfter.ToPoints();
        if (height <= 0D) return drawing;

        double width = options.PageWidth.ToPoints() - options.MarginLeft.ToPoints() - options.MarginRight.ToPoints();
        double widthScale = Math.Min(1D, width / drawing.Width);
        if (drawing.Height * widthScale <= height) return drawing;

        double scale = height / drawing.Height;
        return new OfficeDrawing(drawing.Width * scale, height)
            .AddEffectDrawing(drawing, OfficeTransform.Scale(scale, scale));
    }

    private static void RenderImagePlaceholder(PdfCore.PdfDocument pdf, string? label, MarkdownPdfStyle visualTheme) {
        if (string.IsNullOrWhiteSpace(label)) {
            label = "Image";
        }

        MarkdownPdfFigureStyle figureStyle = visualTheme.FigureStyleSnapshot;
        PdfCore.PdfPanelStyle? panelStyle = figureStyle.PanelStyleSnapshot;
        Action<PdfCore.PdfParagraph> render = builder => builder.AddText("[Image unavailable: " + label + "]").Italic().Color(figureStyle.PlaceholderColorSnapshot);

        if (panelStyle != null) {
            pdf.PanelParagraph(render, panelStyle, color: figureStyle.PlaceholderColorSnapshot);
            return;
        }

        pdf.Paragraph(render, color: figureStyle.PlaceholderColorSnapshot);
    }

    private static PdfCore.PdfImageStyle CreateConverterImageStyle(MarkdownPdfFigureStyle figureStyle, string? altText) {
        PdfCore.PdfImageStyle style = figureStyle.ImageStyleSnapshot;
        style.ScaleDownToFit = true;
        if (!string.IsNullOrWhiteSpace(altText)) {
            style.AltText = altText!.Trim();
        }

        return style;
    }

    private static void RenderCaption(PdfCore.PdfDocument pdf, string? caption, MarkdownPdfFigureStyle figureStyle) {
        if (string.IsNullOrWhiteSpace(caption)) {
            return;
        }

        pdf.Paragraph(builder => {
            builder.AddText(caption!.Trim()).Italic().Color(figureStyle.CaptionColorSnapshot).FontSize(figureStyle.CaptionFontSizeSnapshot);
        }, alignment: figureStyle.CaptionAlignSnapshot, color: figureStyle.CaptionColorSnapshot, style: new PdfCore.PdfParagraphStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(2), SpacingAfter = global::OfficeIMO.OfficeLength.Points(2) });
    }

    private static bool TryReadImageBytes(string path, MarkdownPdfExportOptions options, out byte[] bytes, out string sourceName, out string warningCode, out string warningMessage) {
        bytes = Array.Empty<byte>();
        sourceName = string.Empty;
        warningCode = "unsupported-image";
        warningMessage = "Only resolvable local Markdown images or supported base64 data URI images are embedded in the Markdown PDF adapter.";

        if (!options.IncludeImages) {
            warningCode = "ImagesDisabled";
            warningMessage = "Markdown images are disabled by the selected PDF export profile.";
            return false;
        }

        if (IsDataUri(path)) {
            if (!options.PdfOptions.ResourcePolicy.AllowDataUris) {
                warningCode = "DataUriImageDisabled";
                warningMessage = "Data URI images are disabled by the PDF resource policy.";
                return false;
            }
            return TryReadDataUriImageBytes(path, options, out bytes, out sourceName, out warningCode, out warningMessage);
        }

        if (TryCreateRemoteImageUri(path, out Uri? remoteUri)) {
            if (!options.PdfOptions.ResourcePolicy.AllowRemoteResourceResolution) {
                warningCode = "RemoteImageDisabled";
                warningMessage = "Remote Markdown images are disabled by the PDF resource policy.";
                return false;
            }
            return TryReadRemoteImageBytes(remoteUri!, options, out bytes, out sourceName, out warningCode, out warningMessage);
        }

        if (!options.PdfOptions.ResourcePolicy.AllowLocalFileAccess) {
            warningCode = "LocalImageDisabled";
            warningMessage = "Local Markdown images are disabled by the PDF resource policy.";
            return false;
        }

        if (!TryResolveImagePath(path, options, out string resolvedPath, out warningCode, out warningMessage)) {
            return false;
        }

        bytes = File.ReadAllBytes(resolvedPath);
        sourceName = resolvedPath;
        return true;
    }

    private static bool TryResolveImagePath(
        string path,
        MarkdownPdfExportOptions options,
        out string resolvedPath,
        out string warningCode,
        out string warningMessage) {
        resolvedPath = string.Empty;
        warningCode = "unsupported-image";
        warningMessage = "Only resolvable local Markdown images or supported base64 data URI images are embedded in the Markdown PDF adapter.";

        if (string.IsNullOrWhiteSpace(path) || Uri.TryCreate(path, UriKind.Absolute, out Uri? uri) && !uri.IsFile) {
            return false;
        }

        string candidate = path;
        if (Uri.TryCreate(path, UriKind.Absolute, out Uri? fileUri) && fileUri.IsFile) {
            candidate = fileUri.LocalPath;
        } else if (!Path.IsPathRooted(candidate) && !string.IsNullOrWhiteSpace(options.BaseDirectory)) {
            candidate = Path.Combine(options.BaseDirectory!, candidate);
        }

        string fullPath;
        try {
            fullPath = Path.GetFullPath(candidate);
        } catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException || ex is PathTooLongException) {
            return false;
        }

        if (!File.Exists(fullPath)) {
            return false;
        }

        if (options.RestrictLocalImagesToBaseDirectory &&
            !string.IsNullOrWhiteSpace(options.BaseDirectory)) {
            try {
                if (!IsPathInsideDirectory(fullPath, options.BaseDirectory!)) {
                    warningCode = "LocalImageOutsideBaseDirectory";
                    warningMessage = "Local Markdown image paths must resolve inside MarkdownPdfExportOptions.BaseDirectory.";
                    return false;
                }
            } catch (Exception ex) when (ex is ArgumentException || ex is IOException || ex is NotSupportedException || ex is PathTooLongException || ex is UnauthorizedAccessException) {
                warningCode = "LocalImageOutsideBaseDirectory";
                warningMessage = "Local Markdown image paths must resolve safely inside MarkdownPdfExportOptions.BaseDirectory.";
                return false;
            }
        }

        resolvedPath = fullPath;
        return true;
    }

    private static bool IsPathInsideDirectory(string fullPath, string baseDirectory) {
        string normalizedBase = EnsureTrailingDirectorySeparator(ResolvePhysicalPath(Path.GetFullPath(baseDirectory)));
        string normalizedPath = ResolvePhysicalPath(Path.GetFullPath(fullPath));
        return normalizedPath.StartsWith(normalizedBase, GetPathComparison());
    }

    private static string ResolvePhysicalPath(string fullPath) {
        string normalized = Path.GetFullPath(fullPath);
        string root = Path.GetPathRoot(normalized) ?? string.Empty;
        if (root.Length == 0) throw new ArgumentException("A rooted resource path is required.", nameof(fullPath));

        string current = root;
        string[] segments = normalized.Substring(root.Length)
            .Split(new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar }, StringSplitOptions.RemoveEmptyEntries);
        for (int index = 0; index < segments.Length; index++) {
            string candidate = Path.Combine(current, segments[index]);
            bool isDirectory = Directory.Exists(candidate);
            bool isFile = File.Exists(candidate);
            if (!isDirectory && !isFile) throw new FileNotFoundException("A local PDF resource path component does not exist.", candidate);

#if NET8_0_OR_GREATER
            FileSystemInfo info = isDirectory ? (FileSystemInfo)new DirectoryInfo(candidate) : new FileInfo(candidate);
            FileSystemInfo? target = info.ResolveLinkTarget(returnFinalTarget: true);
            current = target == null ? candidate : target.FullName;
#else
            if ((File.GetAttributes(candidate) & FileAttributes.ReparsePoint) != 0) {
                throw new IOException("Symbolic links and reparse points are not accepted for restricted local PDF resources on this target framework.");
            }
            current = candidate;
#endif
        }

        return Path.GetFullPath(current);
    }

    private static string EnsureTrailingDirectorySeparator(string path) {
        if (path.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal) ||
            path.EndsWith(Path.AltDirectorySeparatorChar.ToString(), StringComparison.Ordinal)) {
            return path;
        }

        return path + Path.DirectorySeparatorChar;
    }

    private static StringComparison GetPathComparison() =>
        Path.DirectorySeparatorChar == '\\' ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

    private static bool TryReadRemoteImageBytes(Uri uri, MarkdownPdfExportOptions options, out byte[] bytes, out string sourceName, out string warningCode, out string warningMessage) {
        bytes = Array.Empty<byte>();
        sourceName = uri.ToString();
        warningCode = "unsupported-image";
        warningMessage = "Remote Markdown images require MarkdownPdfExportOptions.RemoteImageResolver so callers can choose their own download, cache, and trust policy.";

        if (options.RemoteImageResolver == null) {
            return false;
        }

        byte[]? resolvedBytes;
        try {
            resolvedBytes = options.RemoteImageResolver(uri);
        } catch (Exception ex) when (ex is not OutOfMemoryException) {
            warningCode = "RemoteImageResolverFailed";
            warningMessage = "The configured Markdown remote image resolver failed: " + ex.Message;
            return false;
        }

        if (resolvedBytes == null || resolvedBytes.Length == 0) {
            warningMessage = "The configured Markdown remote image resolver did not return image bytes.";
            return false;
        }

        if (resolvedBytes.Length > options.MaxRemoteImageBytes) {
            warningCode = "ImageTooLarge";
            warningMessage = "The resolved Markdown remote image exceeds the configured maximum byte length.";
            return false;
        }

        bytes = resolvedBytes;
        return true;
    }

    private static bool TryReadDataUriImageBytes(string path, MarkdownPdfExportOptions options, out byte[] bytes, out string sourceName, out string warningCode, out string warningMessage) {
        bytes = Array.Empty<byte>();
        sourceName = string.Empty;
        warningCode = "unsupported-image";
        warningMessage = "The Markdown data URI image is not a supported base64 PNG or JPEG image.";

        int commaIndex = path.IndexOf(',');
        if (commaIndex < 0) {
            return false;
        }

        string metadata = path.Substring("data:".Length, commaIndex - "data:".Length);
        string payload = path.Substring(commaIndex + 1);
        string[] parts = metadata.Split(';');
        string mediaType = parts.Length == 0 ? string.Empty : parts[0].Trim().ToLowerInvariant();
        if (mediaType != "image/png" && mediaType != "image/jpeg" && mediaType != "image/jpg" && mediaType != "image/svg+xml") {
            return false;
        }

        bool isBase64 = false;
        for (int i = 1; i < parts.Length; i++) {
            if (string.Equals(parts[i].Trim(), "base64", StringComparison.OrdinalIgnoreCase)) {
                isBase64 = true;
                break;
            }
        }

        if (!isBase64) {
            return false;
        }

        string compactPayload = RemoveAsciiWhitespace(payload);
        long estimatedBytes = compactPayload.Length * 3L / 4L;
        if (estimatedBytes > options.MaxDataUriImageBytes + 2L) {
            warningCode = "ImageTooLarge";
            warningMessage = "The decoded Markdown data URI image exceeds the configured maximum byte length.";
            return false;
        }

        try {
            bytes = OfficeBase64.FromBase64String(compactPayload);
        } catch (FormatException) {
            return false;
        }

        if (bytes.Length > options.MaxDataUriImageBytes) {
            bytes = Array.Empty<byte>();
            warningCode = "ImageTooLarge";
            warningMessage = "The decoded Markdown data URI image exceeds the configured maximum byte length.";
            return false;
        }

        sourceName = mediaType == "image/png" ? "data-uri.png" : mediaType == "image/svg+xml" ? "data-uri.svg" : "data-uri.jpg";
        return true;
    }

    private static bool IsDataUri(string path) {
        return path.StartsWith("data:", StringComparison.OrdinalIgnoreCase);
    }

    private static bool TryCreateRemoteImageUri(string path, out Uri? uri) {
        uri = null;
        if (!Uri.TryCreate(path, UriKind.Absolute, out Uri? parsed)) {
            return false;
        }

        if (parsed.Scheme != Uri.UriSchemeHttp && parsed.Scheme != Uri.UriSchemeHttps) {
            return false;
        }

        uri = parsed;
        return true;
    }

    private static string RemoveAsciiWhitespace(string value) {
        StringBuilder? builder = null;
        for (int i = 0; i < value.Length; i++) {
            char ch = value[i];
            if (ch == ' ' || ch == '\t' || ch == '\r' || ch == '\n') {
                if (builder == null) {
                    builder = new StringBuilder(value.Length);
                    builder.Append(value, 0, i);
                }

                continue;
            }

            builder?.Append(ch);
        }

        return builder == null ? value : builder.ToString();
    }

    private static double GetImageWidthPoints(OfficeImageInfo? info, MarkdownPdfExportOptions options) {
        if (info == null || info.Width <= 0) {
            return options.DefaultImageWidth.ToPoints();
        }

        return info.Width * 72D / info.DpiX;
    }

    private static double GetImageHeightPoints(OfficeImageInfo? info, double width, MarkdownPdfExportOptions options) {
        if (info == null || info.Height <= 0 || info.Width <= 0) {
            return options.DefaultImageHeight.ToPoints();
        }

        return width * info.Height / info.Width;
    }


    private static void AddWarning(MarkdownPdfExportOptions options, string code, string source, string message,
        OfficeConversionLossKind lossKind = OfficeConversionLossKind.Approximation) {
        var warning = new MarkdownPdfExportWarning(code, source, message, lossKind);
        options.Warnings.Add(warning);
        options.Report.Add(warning.ToConversionWarning());
    }
}
