using AngleSharp.Css.Dom;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Net.Http;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private static readonly string[] WordImageSrcSetAttributes = { "srcset", "data-srcset", "data-original-srcset", "data-lazy-srcset" };
        private static readonly string[] WordPictureSourceAttributes = { "src", "data-src", "data-original", "data-original-src", "data-lazy-src" };
        private static readonly string[] WordImageLazySourceAttributes = { "data-src", "data-original", "data-original-src", "data-lazy-src" };
        private static readonly string[] WordImageSourceAttributes = { "src" };

        private Dictionary<string, WordImage> GetStoryImageCache(
            WordParagraph? paragraph, WordHeaderFooter? headerFooter, WordDocument document) {
            OfficeXmlNode story = paragraph != null ? paragraph.LocationNode()
                : headerFooter?.Node() ?? default;
            if (story.IsNone) story = document.DocumentNode();
            if (story.IsNone) throw new InvalidOperationException("The image has no document story.");
            if (!_imageCache.TryGetValue(story, out Dictionary<string, WordImage>? cache)) {
                cache = new Dictionary<string, WordImage>(StringComparer.OrdinalIgnoreCase);
                _imageCache.Add(story, cache);
            }
            return cache;
        }

        private void ProcessImage(
            IHtmlImageElement img,
            WordDocument doc,
            HtmlWordExportOptions options,
            WordParagraph? currentParagraph,
            WordHeaderFooter? headerFooter,
            Func<int?>? resolveContainerWidthTwips = null) {
            var src = ResolveWordImageSource(img, options);
            if (string.IsNullOrEmpty(src)) {
                if (HasImageSourceCandidateAttribute(img)) {
                    string altText = img.AlternativeText ?? string.Empty;
                    AddDiagnostic(options, "image-resource-rejected-by-policy", "Image resource candidates were skipped because their URIs are not allowed by the current image policy.", "responsive image candidates");
                    InsertAltText(currentParagraph, headerFooter, doc, altText);
                }

                return;
            }
            var decl = ParseInlineDeclaration(img.GetAttribute("style"));
            var floatVal = decl.GetPropertyValue("float")?.Trim().ToLowerInvariant();
            var wrap = WordTextWrapping.InLineWithText;
            string? horizontalAlignment = null;
            if (floatVal == "left") {
                wrap = WordTextWrapping.Square;
                horizontalAlignment = "left";
            } else if (floatVal == "right") {
                wrap = WordTextWrapping.Square;
                horizontalAlignment = "right";
            } else if (string.Equals(decl.GetPropertyValue("display")?.Trim(), "block", StringComparison.OrdinalIgnoreCase)) {
                // A picture on a line of its own is Word's top-and-bottom wrapping; auto margins place it.
                wrap = WordTextWrapping.TopAndBottom;
                bool autoLeft = IsAutoMargin(decl.GetPropertyValue("margin-left"));
                bool autoRight = IsAutoMargin(decl.GetPropertyValue("margin-right"));
                horizontalAlignment = autoLeft && autoRight ? "center" : autoLeft ? "right" : "left";
            }

            var alt = img.AlternativeText ?? string.Empty;
            var title = img.GetAttribute("title") ?? string.Empty;
            if (options.ImageProcessing == WordHtmlImageProcessingMode.EmbedDataUriOnly && !src.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)) {
                AddDiagnostic(options, "image-skipped-by-policy", "External image was skipped because only data URI images are enabled.", src);
                InsertAltText(currentParagraph, headerFooter, doc, alt);
                return;
            }

            if (!TryApplyImageSourcePolicy(src, options, currentParagraph, headerFooter, doc, alt)) {
                return;
            }

            if (src.EndsWith(".svg", StringComparison.OrdinalIgnoreCase) || src.StartsWith("data:image/svg+xml", StringComparison.OrdinalIgnoreCase)) {
                ProcessSvgImage(src, img, doc, options, currentParagraph, headerFooter, resolveContainerWidthTwips);
                return;
            }

            double? width = img.DisplayWidth > 0 ? img.DisplayWidth : null;
            double? height = img.DisplayHeight > 0 ? img.DisplayHeight : null;
            width ??= TryResolveImagePercentWidth(decl.GetPropertyValue("width"), doc, resolveContainerWidthTwips);
            width ??= TryResolveImagePercentWidth(img.GetAttribute("width"), doc, resolveContainerWidthTwips);
            width ??= TryParsePixelValue(decl.GetPropertyValue("width"));
            width ??= TryParsePixelValue(img.GetAttribute("width"));
            height ??= TryParsePixelValue(decl.GetPropertyValue("height"));
            height ??= TryParsePixelValue(img.GetAttribute("height"));
            double? maximumWidth = TryResolveImagePercentWidth(decl.GetPropertyValue("max-width"), doc, resolveContainerWidthTwips)
                ?? TryParsePixelValue(decl.GetPropertyValue("max-width"));
            double? contentWidth = width == null && height == null
                ? TryResolveImagePercentWidth("100%", doc, resolveContainerWidthTwips)
                : null;

            WordParagraph? paragraph = currentParagraph;

            Dictionary<string, WordImage> storyCache = GetStoryImageCache(paragraph, headerFooter, doc);
            if (horizontalAlignment == null && storyCache.TryGetValue(src, out var cached)) {
                paragraph ??= headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph();
                var clonedImage = cached.Clone(paragraph);
                ApplyCachedImageSize(clonedImage, cached, width, height);
                FitImageToWidthConstraints(clonedImage, contentWidth, maximumWidth, options, src, alt);
                ApplyImageMetadata(clonedImage, alt, title);
                return;
            }

            WordImage image;
            if (src.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)) {
                if (!TryHandleDataImage(src, doc, options, ref paragraph, headerFooter, wrap, alt, out image)) {
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                }
            } else if (options.ImageProcessing == WordHtmlImageProcessingMode.LinkExternal) {
                if (!TryHandleExternalImage(src, doc, ref paragraph, headerFooter, width, height, wrap, alt, out image)) {
                    AddDiagnostic(options, "image-link-skipped", "External image link could not be created. LinkExternal requires a resolvable source with explicit width and height.", src);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                }
            } else if (Uri.TryCreate(src, UriKind.Absolute, out var uri) && uri.IsFile) {
                long reservedBytes = 0;
                try {
                    reservedBytes = EnsureFileWithinImageLimits(uri.LocalPath, options);
                    paragraph ??= headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph();
                    paragraph.AddImage(uri.LocalPath, null, null, options: new OfficeIMO.Word.WordImageOptions { Wrapping = wrap, AltText = alt });
                    reservedBytes = 0;
                    image = paragraph.Image!;
                } catch (HtmlResourceLimitException ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-resource-too-large", "Image file exceeded the configured byte limit and was replaced with alt text when available.", uri.LocalPath, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                } catch (HtmlResourceTotalLimitException ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-resource-budget-exceeded", "Image file exceeded the configured total byte budget and was replaced with alt text when available.", uri.LocalPath, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                } catch (Exception ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-load-failed", "Image file could not be loaded and was replaced with alt text when available.", uri.LocalPath, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                }
            } else if (File.Exists(src)) {
                long reservedBytes = 0;
                try {
                    reservedBytes = EnsureFileWithinImageLimits(src, options);
                    paragraph ??= headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph();
                    paragraph.AddImage(src, null, null, options: new OfficeIMO.Word.WordImageOptions { Wrapping = wrap, AltText = alt });
                    reservedBytes = 0;
                    image = paragraph.Image!;
                } catch (HtmlResourceLimitException ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-resource-too-large", "Image file exceeded the configured byte limit and was replaced with alt text when available.", src, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                } catch (HtmlResourceTotalLimitException ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-resource-budget-exceeded", "Image file exceeded the configured total byte budget and was replaced with alt text when available.", src, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                } catch (Exception ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-load-failed", "Image file could not be loaded and was replaced with alt text when available.", src, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                }
            } else {
                long reservedBytes = 0;
                try {
                    var data = FetchBytes(new Uri(src), options);
                    reservedBytes = data.LongLength;
                    using var ms = new MemoryStream(data);
                    string fileName = GetFileNameFromUri(src);
                    paragraph ??= headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph();
                    paragraph.AddImage(ms, null, null, new OfficeIMO.Word.WordImageOptions { FileName = fileName, Wrapping = wrap, AltText = alt });
                    reservedBytes = 0;
                    image = paragraph.Image!;
                } catch (HtmlResourceLimitException ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-resource-too-large", "Image resource exceeded the configured byte limit and was replaced with alt text when available.", src, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                } catch (HtmlResourceTotalLimitException ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-resource-budget-exceeded", "Image resource exceeded the configured total byte budget and was replaced with alt text when available.", src, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                } catch (HtmlResourceContentTypeException ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-content-type-rejected", "Image resource content type is not allowed and was replaced with alt text when available.", src, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                } catch (HtmlResourcePolicyException ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-resource-rejected-by-policy", "Image resource was skipped because its address or redirect destination is not allowed by the current image policy.", src, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                } catch (Exception ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    AddDiagnostic(options, "image-load-failed", "Image resource could not be loaded and was replaced with alt text when available.", src, ex);
                    InsertAltText(currentParagraph, headerFooter, doc, alt);
                    return;
                }
            }

            if (horizontalAlignment != null) {
                OfficeXmlNode hPos = image.HorizontalPositionNode();
                OfficeXmlNode offset = hPos.Child(WordXml.Wp, "posOffset");
                if (offset.Exists) offset.Remove();
                if (hPos.Exists) {
                    OfficeXmlNode align = hPos.CreateElement(WordXml.Wp, "align");
                    align.SetInnerText(horizontalAlignment);
                    OfficeXmlNode existing = hPos.Child(WordXml.Wp, "align");
                    hPos.InsertBefore(align, existing);
                    if (existing.Exists) existing.Remove();
                }
                ApplyWrapDistances(image, decl);
            }

            if ((image.Width?.ToPixels()) is double unscaledWidth && (image.Height?.ToPixels()) is double unscaledHeight) {
                _unscaledImageSizes[image] = (unscaledWidth, unscaledHeight);
                ApplyImageSize(image, (unscaledWidth, unscaledHeight), width, height);
            }
            FitImageToWidthConstraints(image, contentWidth, maximumWidth, options, src, alt);
            ApplyImageMetadata(image, alt, title);

            if (horizontalAlignment == null) {
                storyCache[src] = image;
            }
        }

        private void ProcessSvgImage(
            string src,
            IHtmlImageElement img,
            WordDocument doc,
            HtmlWordExportOptions options,
            WordParagraph? currentParagraph,
            WordHeaderFooter? headerFooter,
            Func<int?>? resolveContainerWidthTwips) {
            var decl = ParseInlineDeclaration(img.GetAttribute("style"));
            double? width = img.DisplayWidth > 0 ? img.DisplayWidth : null;
            double? height = img.DisplayHeight > 0 ? img.DisplayHeight : null;
            width ??= TryResolveImagePercentWidth(decl.GetPropertyValue("width"), doc, resolveContainerWidthTwips);
            width ??= TryResolveImagePercentWidth(img.GetAttribute("width"), doc, resolveContainerWidthTwips);
            width ??= TryParsePixelValue(decl.GetPropertyValue("width"));
            width ??= TryParsePixelValue(img.GetAttribute("width"));
            height ??= TryParsePixelValue(decl.GetPropertyValue("height"));
            height ??= TryParsePixelValue(img.GetAttribute("height"));
            double? maximumWidth = TryResolveImagePercentWidth(decl.GetPropertyValue("max-width"), doc, resolveContainerWidthTwips)
                ?? TryParsePixelValue(decl.GetPropertyValue("max-width"));
            double? contentWidth = width == null && height == null
                ? TryResolveImagePercentWidth("100%", doc, resolveContainerWidthTwips)
                : null;
            var alt = img.AlternativeText;
            var title = img.GetAttribute("title") ?? string.Empty;

            if (options.ImageProcessing == WordHtmlImageProcessingMode.EmbedDataUriOnly && !src.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)) {
                AddDiagnostic(options, "image-skipped-by-policy", "External SVG image was skipped because only data URI images are enabled.", src);
                InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
                return;
            }

            long reservedBytes = 0;
            try {
                string svgContent;
                if (src.StartsWith("data:image/svg+xml", StringComparison.OrdinalIgnoreCase)) {
                    if (!HtmlImageDataUri.TryParse(src, out var dataUri)) {
                        AddDiagnostic(options, "svg-data-uri-invalid", "SVG data URI could not be parsed and was skipped.", src);
                        InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
                        return;
                    }
                    EnsureImageContentTypeAllowed(dataUri.MediaType, options);
                    if (dataUri.IsBase64) {
                        var estimatedBytes = dataUri.EstimateDecodedByteCount();
                        if (options.MaxImageBytes.HasValue && estimatedBytes > options.MaxImageBytes.Value) {
                            AddDiagnostic(options, "image-resource-too-large", "SVG data URI exceeded the configured byte limit and was replaced with alt text when available.", "data:image/svg+xml");
                            InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
                            return;
                        }
                        if (!TryReserveImageBytes(estimatedBytes, options, "data:image/svg+xml")) {
                            InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
                            return;
                        }
                        reservedBytes = estimatedBytes;
                        var bytes = dataUri.DecodeBytes();
                        svgContent = Encoding.UTF8.GetString(bytes);
                    } else {
                        svgContent = dataUri.DecodeText();
                        var svgByteCount = Encoding.UTF8.GetByteCount(svgContent);
                        if (options.MaxImageBytes.HasValue && svgByteCount > options.MaxImageBytes.Value) {
                            AddDiagnostic(options, "image-resource-too-large", "SVG data URI exceeded the configured byte limit and was replaced with alt text when available.", "data:image/svg+xml");
                            InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
                            return;
                        }
                        if (!TryReserveImageBytes(svgByteCount, options, "data:image/svg+xml")) {
                            InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
                            return;
                        }
                        reservedBytes = svgByteCount;
                    }
                } else if (Uri.TryCreate(src, UriKind.Absolute, out var uri) && uri.IsFile) {
                    reservedBytes = EnsureFileWithinImageLimits(uri.LocalPath, options);
                    svgContent = File.ReadAllText(uri.LocalPath);
                } else if (File.Exists(src)) {
                    reservedBytes = EnsureFileWithinImageLimits(src, options);
                    svgContent = File.ReadAllText(src);
                } else {
                    svgContent = FetchString(new Uri(src), options, out reservedBytes);
                }

                try {
                    var paragraph = currentParagraph ?? (headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph());
                    SvgHelper.AddSvg(paragraph, svgContent, width, height, alt ?? string.Empty);
                    if (paragraph.Image != null) {
                        FitImageToWidthConstraints(paragraph.Image, contentWidth, maximumWidth, options, src, alt ?? string.Empty);
                        ApplyImageMetadata(paragraph.Image, alt ?? string.Empty, title);
                    }
                    GetStoryImageCache(paragraph, headerFooter, doc)[src] = paragraph.Image!;
                    reservedBytes = 0;
                } catch (Exception ex) {
                    ReleaseImageBytes(reservedBytes, options);
                    reservedBytes = 0;
                    AddDiagnostic(options, "svg-embed-failed", "SVG image could not be embedded and was replaced with alt text when available.", src, ex);
                    if (!string.IsNullOrEmpty(alt)) {
                        var paragraph = currentParagraph ?? (headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph());
                        paragraph.AddText(alt ?? string.Empty);
                    }
                }
            } catch (HtmlResourceLimitException ex) {
                ReleaseImageBytes(reservedBytes, options);
                AddDiagnostic(options, "image-resource-too-large", "SVG image resource exceeded the configured byte limit and was replaced with alt text when available.", src, ex);
                InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
            } catch (HtmlResourceTotalLimitException ex) {
                ReleaseImageBytes(reservedBytes, options);
                AddDiagnostic(options, "image-resource-budget-exceeded", "SVG image resource exceeded the configured total byte budget and was replaced with alt text when available.", src, ex);
                InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
            } catch (HtmlResourceContentTypeException ex) {
                ReleaseImageBytes(reservedBytes, options);
                AddDiagnostic(options, "image-content-type-rejected", "SVG image resource content type is not allowed and was replaced with alt text when available.", src, ex);
                InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
            } catch (HtmlResourcePolicyException ex) {
                ReleaseImageBytes(reservedBytes, options);
                AddDiagnostic(options, "image-resource-rejected-by-policy", "SVG image resource was skipped because its address or redirect destination is not allowed by the current image policy.", src, ex);
                InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
            } catch (Exception ex) {
                ReleaseImageBytes(reservedBytes, options);
                AddDiagnostic(options, "svg-load-failed", "SVG image could not be loaded and was replaced with alt text when available.", src, ex);
                InsertAltText(currentParagraph, headerFooter, doc, alt ?? string.Empty);
            }
        }

        private static bool IsAutoMargin(string? value) =>
            string.Equals(value?.Trim(), "auto", StringComparison.OrdinalIgnoreCase);

        // The margins of a floating picture are Word's distances between the picture and the text.
        private static void ApplyWrapDistances(WordImage image, ICssStyleDeclaration declaration) {
            OfficeXmlNode anchor = image.ImageDrawingNode.Child(WordXml.Wp, "anchor");
            if (anchor.IsNone) return;
            SetDistance("distT", declaration.GetPropertyValue("margin-top"));
            SetDistance("distR", declaration.GetPropertyValue("margin-right"));
            SetDistance("distB", declaration.GetPropertyValue("margin-bottom"));
            SetDistance("distL", declaration.GetPropertyValue("margin-left"));

            // A margin the HTML leaves out keeps Word's default distance for the new anchor.
            void SetDistance(string name, string? value) {
                if (string.IsNullOrWhiteSpace(value) || IsAutoMargin(value)) return;
                // Any CSS length, in Word's 635 EMUs a twip; a value that is not a length keeps the default.
                // Zero is no gap and a negative margin is clamped to none.
                if (!TryConvertToTwipAllowNegative(ParseInlineDeclaration($"margin-left:{value}").GetProperty("margin-left")?.RawValue, out int twips)) return;
                anchor.SetAttribute(name, (Math.Max(0, twips) * 635L).ToString(CultureInfo.InvariantCulture));
            }
        }

        private static double? TryParsePixelValue(string? value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return null;
            }
            var trimmed = value!.Trim().ToLowerInvariant();
            if (trimmed.EndsWith("px", StringComparison.Ordinal)) {
                trimmed = trimmed.Substring(0, trimmed.Length - 2);
            }
            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParseFinite(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out double result)) {
                return result > 0 ? result : null;
            }
            return null;
        }

        /// <summary>
        /// Resolves percentage image widths against a lazily supplied container width. The
        /// supplier is intentionally not evaluated for fixed, missing, or invalid widths.
        /// </summary>
        internal static double? TryResolveImagePercentWidth(
            string? value,
            WordDocument doc,
            Func<int?>? resolveContainerWidthTwips) {
            if (string.IsNullOrWhiteSpace(value)) {
                return null;
            }

            var trimmed = value!.Trim();
            if (!trimmed.EndsWith("%", StringComparison.Ordinal)) {
                return null;
            }

            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParseFinite(trimmed.Substring(0, trimmed.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) || percent <= 0) {
                return null;
            }

            int? containerWidthTwips = resolveContainerWidthTwips?.Invoke();
            double contentWidthTwips;
            if (containerWidthTwips.HasValue && containerWidthTwips.Value > 0) {
                contentWidthTwips = containerWidthTwips.Value;
            } else {
                var section = doc.Sections.Count > 0 ? doc.Sections[doc.Sections.Count - 1] : null;
                var pageWidthTwips = section?.PageSetup.Size.Width?.ToTwips() ?? checked((uint)(WordPageSize.A4.Width.ToTwips()));
                var leftMarginTwips = section?.PageSetup.Margins.Left?.ToTwips() ?? 1440U;
                var rightMarginTwips = section?.PageSetup.Margins.Right?.ToTwips() ?? 1440U;
                contentWidthTwips = Math.Max(0D, pageWidthTwips - leftMarginTwips - rightMarginTwips);
            }
            if (contentWidthTwips <= 0) {
                return null;
            }

            return contentWidthTwips / 15D * (percent / 100D);
        }

        private static string GetFileNameFromUri(string src) {
            try {
                var uriSrc = new Uri(src);
                var fileName = Path.GetFileName(uriSrc.LocalPath);
                return string.IsNullOrEmpty(fileName) ? "image" : fileName;
            } catch (UriFormatException) {
                return "image";
            }
        }

        private static void InsertAltText(WordParagraph? currentParagraph, WordHeaderFooter? headerFooter, WordDocument doc, string alt) {
            if (string.IsNullOrEmpty(alt)) {
                return;
            }
            var paragraph = currentParagraph ?? (headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph());
            paragraph.AddText(alt);
        }

        private static void ApplyImageMetadata(WordImage image, string alt, string? title) {
            image.AltText = alt;
            image.AltTextTitle = string.IsNullOrEmpty(title) ? null : title;
        }

        private long EnsureFileWithinImageLimits(string path, HtmlWordExportOptions options) {
            var length = new FileInfo(path).Length;
            if (options.MaxImageBytes.HasValue && length > options.MaxImageBytes.Value) {
                throw new HtmlResourceLimitException($"Resource length {length} bytes exceeds limit {options.MaxImageBytes.Value} bytes.");
            }
            if (options.MaxDecodedImagePixels.HasValue) {
                using var imageStream = File.OpenRead(path);
                EnsureDecodedImageWithinLimits(imageStream, options);
            }
            ReserveImageBytes(length, options);
            return length;
        }

        private bool TryHandleExternalImage(string src, WordDocument doc, ref WordParagraph? paragraph, WordHeaderFooter? headerFooter, double? width, double? height, WordTextWrapping wrap, string alt, out WordImage image) {
            image = null!;
            if (!width.HasValue || !height.HasValue) {
                return false;
            }

            if (Uri.TryCreate(src, UriKind.Absolute, out var uri)) {
                paragraph ??= headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph();
                if (uri.IsFile) {
                    paragraph.AddTrustedExternalImage(uri, width.Value, height.Value, wrap, description: alt);
                } else {
                    paragraph.AddLinkedImage(uri, OfficeIMO.OfficeLength.Pixels(width.Value), OfficeIMO.OfficeLength.Pixels(height.Value), options: new OfficeIMO.Word.WordImageOptions { Wrapping = wrap, AltText = alt });
                }
                image = paragraph.Image!;
                return true;
            }

            if (File.Exists(src)) {
                var fileUri = new Uri(Path.GetFullPath(src));
                paragraph ??= headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph();
                paragraph.AddTrustedExternalImage(fileUri, width.Value, height.Value, wrap, description: alt);
                image = paragraph.Image!;
                return true;
            }

            return false;
        }

        private bool TryHandleDataImage(string src, WordDocument doc, HtmlWordExportOptions options, ref WordParagraph? paragraph, WordHeaderFooter? headerFooter, WordTextWrapping wrap, string alt, out WordImage image) {
            image = null!;
            if (!HtmlImageDataUri.TryParse(src, out var dataUri)) {
                AddDiagnostic(options, "image-data-uri-invalid", "Image data URI could not be parsed and was skipped.", src);
                return false;
            }
            long reservedBytes = 0;
            try {
                if (!IsImageContentTypeAllowed(dataUri.MediaType, options)) {
                    AddDiagnostic(options, "image-content-type-rejected", "Image data URI content type is not allowed and was replaced with alt text when available.", "data:" + dataUri.MediaType);
                    return false;
                }

                string ext = dataUri.FileExtension.TrimStart('.');
                if (dataUri.IsBase64) {
                    var estimatedBytes = dataUri.EstimateDecodedByteCount();
                    if (options.MaxImageBytes.HasValue && estimatedBytes > options.MaxImageBytes.Value) {
                        AddDiagnostic(options, "image-resource-too-large", "Image data URI exceeded the configured byte limit and was replaced with alt text when available.", "data:image");
                        return false;
                    }
                    if (!dataUri.TryDecodeBytes(out byte[] bytes)) {
                        AddDiagnostic(options, "image-data-uri-invalid", "Image data URI could not be decoded or embedded and was replaced with alt text when available.", src);
                        return false;
                    }
                    if (options.MaxImageBytes.HasValue && bytes.LongLength > options.MaxImageBytes.Value) {
                        AddDiagnostic(options, "image-resource-too-large", "Image data URI exceeded the configured byte limit and was replaced with alt text when available.", "data:image");
                        return false;
                    }
                    using (var inspectionStream = new MemoryStream(bytes, writable: false)) EnsureDecodedImageWithinLimits(inspectionStream, options);
                    if (!TryReserveImageBytes(bytes.LongLength, options, "data:image")) {
                        return false;
                    }
                    reservedBytes = bytes.LongLength;
                    paragraph ??= headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph();
                    using var imageStream = new MemoryStream(bytes);
                    paragraph.AddImage(imageStream, null, null, new OfficeIMO.Word.WordImageOptions { FileName = "image." + ext, Wrapping = wrap, AltText = alt });
                } else {
                    if (!dataUri.MediaType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase)) {
                        AddDiagnostic(options, "image-data-uri-unsupported", "Non-base64 data URI image was skipped because only SVG text data URIs are supported.", src);
                        return false;
                    }
                    var svgContent = dataUri.DecodeText();
                    if (options.MaxImageBytes.HasValue && Encoding.UTF8.GetByteCount(svgContent) > options.MaxImageBytes.Value) {
                        AddDiagnostic(options, "image-resource-too-large", "SVG data URI exceeded the configured byte limit and was replaced with alt text when available.", "data:image/svg+xml");
                        return false;
                    }
                    var svgByteCount = Encoding.UTF8.GetByteCount(svgContent);
                    if (!TryReserveImageBytes(svgByteCount, options, "data:image/svg+xml")) {
                        return false;
                    }
                    reservedBytes = svgByteCount;
                    paragraph ??= headerFooter != null ? headerFooter.AddParagraph() : doc.AddParagraph();
                    SvgHelper.AddSvg(paragraph, svgContent, null, null, alt);
                }
                image = paragraph.Image!;
                reservedBytes = 0;
                return true;
            } catch (Exception ex) {
                ReleaseImageBytes(reservedBytes, options);
                AddDiagnostic(options, "image-data-uri-invalid", "Image data URI could not be decoded or embedded and was replaced with alt text when available.", src, ex);
                return false;
            }
        }

        private static Uri? ResolveImageBaseUri(IHtmlImageElement img, HtmlWordExportOptions options) {
            if (!string.IsNullOrEmpty(options.BasePath)) {
                return null;
            }

            if (TryGetUsableDocumentBaseUri(img.BaseUrl?.Href, out var baseUri)) {
                return baseUri;
            }

            return null;
        }

        private string ResolveWordImageSource(IHtmlImageElement img, HtmlWordExportOptions options) {
            string firstResolved = string.Empty;
            int remoteCandidateProbeCount = 0;
            foreach (string candidate in EnumerateWordImageSourceCandidates(img, options)) {
                string resolved = ResolveImageSourcePath(candidate, img, options);
                if (string.IsNullOrWhiteSpace(resolved)) {
                    continue;
                }

                if (IsUnresolvedRelativeImageSource(resolved)) {
                    if (string.IsNullOrEmpty(firstResolved)) {
                        firstResolved = resolved;
                    }

                    continue;
                }

                if (IsImageSourceAllowedForCurrentMode(resolved, img, options, out _)) {
                    if (IsRemoteEmbeddedImageSource(resolved, options)) {
                        if (!CanProbeRemoteImageCandidate(options, remoteCandidateProbeCount)) {
                            if (string.IsNullOrEmpty(firstResolved)) {
                                firstResolved = resolved;
                            }

                            continue;
                        }

                        remoteCandidateProbeCount++;
                        if (!TryFetchRemoteImageCandidate(resolved, options)) {
                            if (string.IsNullOrEmpty(firstResolved)) {
                                firstResolved = resolved;
                            }

                            continue;
                        }
                    }

                    if (IsLocalEmbeddedImageSource(resolved, options) && !TryProbeLocalImageCandidate(resolved, options)) {
                        if (string.IsNullOrEmpty(firstResolved)) {
                            firstResolved = resolved;
                        }

                        continue;
                    }

                    return resolved;
                }

                if (string.IsNullOrEmpty(firstResolved)) {
                    firstResolved = resolved;
                }
            }

            return firstResolved;
        }

        private static bool CanProbeRemoteImageCandidate(HtmlWordExportOptions options, int probeCount) {
            return !options.MaxRemoteImageCandidateProbes.HasValue
                || probeCount < options.MaxRemoteImageCandidateProbes.Value;
        }

        private static IEnumerable<string> EnumerateWordImageSourceCandidates(IHtmlImageElement img, HtmlWordExportOptions options) {
            Uri? baseUri = ResolveImageBaseUri(img, options);
            var responsiveCandidateState = new ResponsiveImageCandidateState(options);
            if (img.ParentElement != null
                && img.ParentElement.TagName.Equals("PICTURE", StringComparison.OrdinalIgnoreCase)) {
                foreach (var child in img.ParentElement.Children) {
                    if (!child.TagName.Equals("SOURCE", StringComparison.OrdinalIgnoreCase)) {
                        continue;
                    }

                    if (!IsImageContentTypeAllowed(child.GetAttribute("type"), options)) {
                        continue;
                    }

                    foreach (string candidate in ResolveImageCandidatesFromSourceElement(child, img, baseUri, options, responsiveCandidateState)) {
                        yield return candidate;
                        if (responsiveCandidateState.HasReachedAnyLimit) {
                            break;
                        }
                    }

                    if (responsiveCandidateState.HasReachedAnyLimit) {
                        break;
                    }
                }
            }

            foreach (string candidate in ResolveImageUrlAttributeCandidates(img, baseUri, WordImageLazySourceAttributes, options, responsiveCandidateState)) {
                yield return candidate;
            }

            foreach (string candidate in ResolveImageSrcSetCandidates(img, baseUri, options, responsiveCandidateState)) {
                yield return candidate;
                if (responsiveCandidateState.HasReachedAnyLimit) {
                    break;
                }
            }

            foreach (string candidate in ResolveImageUrlAttributeCandidates(img, baseUri, WordImageSourceAttributes, options, responsiveCandidateState)) {
                yield return candidate;
            }
        }

        private static IEnumerable<string> ResolveImageCandidatesFromSourceElement(AngleSharp.Dom.IElement sourceElement, IHtmlImageElement img, Uri? baseUri, HtmlWordExportOptions options, ResponsiveImageCandidateState state) {
            foreach (string attributeName in WordImageSrcSetAttributes) {
                foreach (HtmlSrcSetCandidate candidate in HtmlSrcSetParser.Enumerate(sourceElement.GetAttribute(attributeName))) {
                    string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(candidate.Url, baseUri, options.ResourceUrlPolicy);
                    if (!IsResolvedImageCandidateAllowedForEnumeration(resolved, img, options)) {
                        state.TrackRejectedResponsiveCandidate();
                        if (state.HasReachedScanLimit) {
                            yield break;
                        }

                        continue;
                    }

                    if (!state.TryTrackResponsiveCandidate(resolved, out string tracked)) {
                        if (state.HasReachedAnyLimit) {
                            yield break;
                        }

                        continue;
                    }

                    yield return tracked;
                    if (state.HasReachedAnyLimit) {
                        yield break;
                    }
                }
            }

            foreach (string attributeName in WordPictureSourceAttributes) {
                if (state.HasReachedAnyLimit) {
                    yield break;
                }

                string? rawValue = sourceElement.GetAttribute(attributeName);
                if (string.IsNullOrWhiteSpace(rawValue)) {
                    continue;
                }

                string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(rawValue, baseUri, options.ResourceUrlPolicy);
                if (!IsResolvedImageCandidateAllowedForEnumeration(resolved, img, options)) {
                    state.TrackRejectedResponsiveCandidate();
                    continue;
                }

                if (state.TryTrackResponsiveCandidate(resolved, out string tracked)) {
                    yield return tracked;
                }
            }
        }

        private static IEnumerable<string> ResolveImageSrcSetCandidates(IHtmlImageElement img, Uri? baseUri, HtmlWordExportOptions options, ResponsiveImageCandidateState state) {
            foreach (string attributeName in WordImageSrcSetAttributes) {
                foreach (HtmlSrcSetCandidate candidate in HtmlSrcSetParser.Enumerate(img.GetAttribute(attributeName))) {
                    string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(candidate.Url, baseUri, options.ResourceUrlPolicy);
                    if (!IsResolvedImageCandidateAllowedForEnumeration(resolved, img, options)) {
                        state.TrackRejectedResponsiveCandidate();
                        if (state.HasReachedScanLimit) {
                            yield break;
                        }

                        continue;
                    }

                    if (!state.TryTrackResponsiveCandidate(resolved, out string tracked)) {
                        if (state.HasReachedAnyLimit) {
                            yield break;
                        }

                        continue;
                    }

                    yield return tracked;
                    if (state.HasReachedAnyLimit) {
                        yield break;
                    }
                }
            }
        }

        private static IEnumerable<string> ResolveImageUrlAttributeCandidates(IHtmlImageElement img, Uri? baseUri, IEnumerable<string> attributeNames, HtmlWordExportOptions options, ResponsiveImageCandidateState state) {
            foreach (string attributeName in attributeNames) {
                string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(img.GetAttribute(attributeName), baseUri, options.ResourceUrlPolicy);
                if (state.TryTrackFixedCandidate(resolved, out string tracked)) {
                    yield return tracked;
                }
            }
        }

        private static bool IsResolvedImageCandidateAllowedForEnumeration(string? resolved, IHtmlImageElement img, HtmlWordExportOptions options) {
            if (string.IsNullOrWhiteSpace(resolved)) {
                return false;
            }

            string source = resolved!;
            if (options.ImageProcessing == WordHtmlImageProcessingMode.EmbedDataUriOnly
                && !source.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            if (options.ImageProcessing == WordHtmlImageProcessingMode.LinkExternal
                && !source.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)
                && !HasExternalImageDimensionHints(img)) {
                return false;
            }

            if (!IsImageSourceAllowed(source, options, out _)) {
                return false;
            }

            return !source.StartsWith("data:", StringComparison.OrdinalIgnoreCase)
                || source.StartsWith("data:image", StringComparison.OrdinalIgnoreCase);
        }

        private sealed class ResponsiveImageCandidateState {
            private readonly HtmlWordExportOptions _options;
            private readonly HashSet<string> _seen = new HashSet<string>(StringComparer.Ordinal);
            private int _count;
            private int _scanned;

            internal ResponsiveImageCandidateState(HtmlWordExportOptions options) {
                _options = options;
            }

            internal bool HasReachedLimit => _options.MaxImageSourceCandidates.HasValue
                && _count >= _options.MaxImageSourceCandidates.Value;

            internal bool HasReachedScanLimit => _options.MaxImageSourceCandidates.HasValue
                && _scanned >= GetResponsiveCandidateScanLimit(_options.MaxImageSourceCandidates.Value);

            internal bool HasReachedAnyLimit => HasReachedLimit || HasReachedScanLimit;

            internal void TrackRejectedResponsiveCandidate() {
                _scanned++;
            }

            internal bool TryTrackResponsiveCandidate(string? candidate, out string tracked) {
                tracked = string.Empty;
                _scanned++;
                if (string.IsNullOrWhiteSpace(candidate) || HasReachedLimit || !_seen.Add(candidate!)) {
                    return false;
                }

                _count++;
                tracked = candidate!;
                return true;
            }

            internal bool TryTrackFixedCandidate(string? candidate, out string tracked) {
                tracked = string.Empty;
                if (string.IsNullOrWhiteSpace(candidate) || !_seen.Add(candidate!)) {
                    return false;
                }

                tracked = candidate!;
                return true;
            }

            private static long GetResponsiveCandidateScanLimit(int maxCandidates) {
                return Math.Max((long)maxCandidates, (long)maxCandidates * 4L);
            }
        }

        private static bool HasImageSourceCandidateAttribute(IHtmlImageElement img) {
            if (HasAnyAttribute(img, WordImageLazySourceAttributes)
                || HasAnyAttribute(img, WordImageSrcSetAttributes)
                || HasAnyAttribute(img, WordImageSourceAttributes)) {
                return true;
            }

            if (img.ParentElement == null
                || !img.ParentElement.TagName.Equals("PICTURE", StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            foreach (var child in img.ParentElement.Children) {
                if (!child.TagName.Equals("SOURCE", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }

                if (HasAnyAttribute(child, WordImageSrcSetAttributes)
                    || HasAnyAttribute(child, WordPictureSourceAttributes)) {
                    return true;
                }
            }

            return false;
        }

        private static bool HasAnyAttribute(AngleSharp.Dom.IElement element, IEnumerable<string> attributeNames) {
            foreach (string attributeName in attributeNames) {
                if (!string.IsNullOrWhiteSpace(element.GetAttribute(attributeName))) {
                    return true;
                }
            }

            return false;
        }

        private static string ResolveImageSourcePath(string source, IHtmlImageElement img, HtmlWordExportOptions options) {
            if (string.IsNullOrWhiteSpace(source)
                || source.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)
                || Uri.TryCreate(source, UriKind.Absolute, out _)) {
                return source ?? string.Empty;
            }

            if (!string.IsNullOrEmpty(options.BasePath)) {
                string root = Path.GetFullPath(options.BasePath);
                string relative = source.Replace('\\', Path.DirectorySeparatorChar).Replace('/', Path.DirectorySeparatorChar);
                string candidate = Path.GetFullPath(Path.Combine(root, relative));
                string rootPrefix = root.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                    ? root
                    : root + Path.DirectorySeparatorChar;
                if (!candidate.StartsWith(rootPrefix, StringComparison.Ordinal)) {
                    return string.Empty;
                }
                return candidate;
            }

            if (TryGetUsableDocumentBaseUri(img.BaseUrl?.Href, out var baseUri)) {
                return new Uri(baseUri, source).ToString();
            }

            return source;
        }

        private static bool IsUnresolvedRelativeImageSource(string source) {
            if (string.IsNullOrWhiteSpace(source)
                || source.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)
                || Uri.TryCreate(source, UriKind.Absolute, out _)
                || File.Exists(source)) {
                return false;
            }

            try {
                return !Path.IsPathRooted(source);
            } catch (ArgumentException) {
                return true;
            }
        }

        private static bool TryGetUsableDocumentBaseUri(string? value, out Uri baseUri) {
            baseUri = null!;
            if (string.IsNullOrWhiteSpace(value)
                || string.Equals(value, "http://localhost/", StringComparison.OrdinalIgnoreCase)
                || !Uri.TryCreate(value, UriKind.Absolute, out Uri? candidate)
                || string.Equals(candidate.Scheme, "about", StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            baseUri = candidate;
            return true;
        }

        private async Task PrefetchRemoteImagesAsync(
            IHtmlDocument document,
            HtmlWordExportOptions options,
            CancellationToken cancellationToken) =>
            await PrefetchRemoteImagesAsync(
                document.QuerySelectorAll("img").OfType<IHtmlImageElement>(),
                options,
                cancellationToken).ConfigureAwait(false);

        private async Task PrefetchRemoteImagesAsync(
            IEnumerable<IHtmlImageElement> images,
            HtmlWordExportOptions options,
            CancellationToken cancellationToken) {
            var sources = new List<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (IHtmlImageElement image in images) {
                cancellationToken.ThrowIfCancellationRequested();
                int remoteCandidateProbeCount = 0;
                foreach (string candidate in EnumerateWordImageSourceCandidates(image, options)) {
                    string resolved = ResolveImageSourcePath(candidate, image, options);
                    if (!IsRemoteEmbeddedImageSource(resolved, options)
                        || !IsImageSourceAllowedForCurrentMode(resolved, image, options, out _)) {
                        continue;
                    }

                    if (!CanProbeRemoteImageCandidate(options, remoteCandidateProbeCount)) {
                        continue;
                    }

                    remoteCandidateProbeCount++;
                    if (Uri.TryCreate(resolved, UriKind.Absolute, out Uri? canonicalUri) &&
                        seen.Add(canonicalUri.AbsoluteUri)) {
                        sources.Add(canonicalUri.AbsoluteUri);
                    }
                }
            }

            if (sources.Count == 0) {
                return;
            }

            // A total byte budget requires deterministic, ordered reservations so a response whose
            // declared length exceeds the remaining budget can be rejected before its body is read.
            int concurrency = options.MaxTotalImageBytes.HasValue
                ? 1
                : Math.Min(options.MaxConcurrentResourceLoads, sources.Count);
            int nextIndex = -1;
            var workers = new Task[concurrency];
            for (int workerIndex = 0; workerIndex < workers.Length; workerIndex++) {
                workers[workerIndex] = PrefetchWorkerAsync();
            }

            await Task.WhenAll(workers).ConfigureAwait(false);

            async Task PrefetchWorkerAsync() {
                while (true) {
                    int index = Interlocked.Increment(ref nextIndex);
                    if (index >= sources.Count) {
                        return;
                    }

                    cancellationToken.ThrowIfCancellationRequested();
                    await PrefetchRemoteImageCandidateAsync(sources[index], options, cancellationToken).ConfigureAwait(false);
                }
            }
        }

        private async Task PrefetchRemoteImageCandidateAsync(
            string source,
            HtmlWordExportOptions options,
            CancellationToken cancellationToken) {
            if (!Uri.TryCreate(source, UriKind.Absolute, out Uri? uri)
                || _remoteImageBytesCache.ContainsKey(uri.AbsoluteUri)
                || _remoteImageFailureCache.ContainsKey(uri.AbsoluteUri)) {
                return;
            }

            try {
                using var cts = _resourceTimeout.HasValue
                    ? CancellationTokenSource.CreateLinkedTokenSource(cancellationToken)
                    : null;
                CancellationToken token = cts?.Token ?? cancellationToken;
                if (cts != null && _resourceTimeout.HasValue) {
                    cts.CancelAfter(_resourceTimeout.Value);
                }

                using var response = await FetchRemoteResourceAsync(
                    uri, options.AllowedImageUriSchemes, options.AllowedImageHosts,
                    token, options.ResourceUrlPolicy).ConfigureAwait(false);
                response.EnsureSuccessStatusCode();
                EnsureImageContentTypeAllowed(response.Content.Headers.ContentType?.MediaType, options);
                (long? limit, bool totalBudgetLimit) = GetRemoteImagePrefetchReadLimit(options);
                byte[] bytes = await ReadContentWithLimitAsync(
                    response.Content,
                    limit,
                    totalBudgetLimit,
                    token).ConfigureAwait(false);
                if (!IsEmbeddableImageData(bytes, out string detail)) {
                    throw new InvalidDataException(detail);
                }

                _remoteImageBytesCache[uri.AbsoluteUri] = bytes;
                Interlocked.Add(ref _remoteImageBytesFetched, bytes.LongLength);
            } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
                throw;
            } catch (Exception ex) {
                _remoteImageFailureCache[uri.AbsoluteUri] = ex;
            }
        }

        private byte[] FetchBytes(Uri uri, HtmlWordExportOptions options) {
            string cacheKey = uri.AbsoluteUri;
            if (_remoteImageBytesCache.TryGetValue(cacheKey, out byte[]? cachedBytes)) {
                using (var imageStream = new MemoryStream(cachedBytes, writable: false)) EnsureDecodedImageWithinLimits(imageStream, options);
                ReserveImageBytes(cachedBytes.LongLength, options);
                return cachedBytes;
            }

            if (_remoteImageFailureCache.TryGetValue(cacheKey, out Exception? cachedFailure)) {
                throw cachedFailure;
            }

            throw new InvalidOperationException("Remote image resources must be prepared by the asynchronous conversion pipeline before document projection.");
        }

        private bool TryFetchRemoteImageCandidate(string source, HtmlWordExportOptions options) {
            if (!Uri.TryCreate(source, UriKind.Absolute, out var uri)) {
                return false;
            }

            long reservedBytes = 0;
            try {
                byte[] bytes = FetchBytes(uri, options);
                reservedBytes = bytes.LongLength;
                if (!IsEmbeddableImageData(bytes, out var detail)) {
                    _remoteImageBytesCache.TryRemove(uri.AbsoluteUri, out _);
                    _remoteImageFailureCache[uri.AbsoluteUri] = new InvalidDataException(detail);
                    return false;
                }

                _remoteImageBytesCache[uri.AbsoluteUri] = bytes;
                _remoteImageFailureCache.TryRemove(uri.AbsoluteUri, out _);
                return true;
            } catch (OperationCanceledException ex) when (!_cancellationToken.IsCancellationRequested) {
                _remoteImageFailureCache[uri.AbsoluteUri] = ex;
                return false;
            } catch (OperationCanceledException) {
                throw;
            } catch (Exception ex) {
                _remoteImageFailureCache[uri.AbsoluteUri] = ex;
                return false;
            } finally {
                ReleaseImageBytes(reservedBytes, options);
            }
        }

        private string FetchString(Uri uri, HtmlWordExportOptions options, out long reservedBytes) {
            var bytes = FetchBytes(uri, options);
            reservedBytes = bytes.LongLength;
            return Encoding.UTF8.GetString(bytes);
        }

        private (long? Limit, bool LimitedByTotalBudget) GetRemoteImagePrefetchReadLimit(HtmlWordExportOptions options) {
            long? limit = options.MaxImageBytes;
            bool limitedByTotalBudget = false;
            if (options.MaxTotalImageBytes.HasValue) {
                long remaining = options.MaxTotalImageBytes.Value - _remoteImageBytesFetched;
                if (remaining <= 0) {
                    throw new HtmlResourceTotalLimitException($"Remote image fetch budget is exhausted; limit is {options.MaxTotalImageBytes.Value} bytes.");
                }

                if (!limit.HasValue || remaining < limit.Value) {
                    limit = remaining;
                    limitedByTotalBudget = true;
                }
            }

            return (limit, limitedByTotalBudget);
        }

        private static async Task<byte[]> ReadContentWithLimitAsync(
            HttpContent content,
            long? maxBytes,
            bool totalBudgetLimit,
            CancellationToken cancellationToken) {
            if (maxBytes.HasValue && content.Headers.ContentLength.HasValue && content.Headers.ContentLength.Value > maxBytes.Value) {
                if (totalBudgetLimit) {
                    throw new HtmlResourceTotalLimitException($"Resource length {content.Headers.ContentLength.Value} bytes exceeds remaining total image budget {maxBytes.Value} bytes.");
                }

                throw new HtmlResourceLimitException($"Resource length {content.Headers.ContentLength.Value} bytes exceeds limit {maxBytes.Value} bytes.");
            }

            using var stream = await content.ReadAsStreamAsync().ConfigureAwait(false);
            using var memory = new MemoryStream();
            var buffer = new byte[81920];
            long total = 0;
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = await stream.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false);
                if (read == 0) {
                    break;
                }

                total += read;
                if (maxBytes.HasValue && total > maxBytes.Value) {
                    if (totalBudgetLimit) {
                        throw new HtmlResourceTotalLimitException($"Resource length exceeded remaining total image budget {maxBytes.Value} bytes.");
                    }

                    throw new HtmlResourceLimitException($"Resource length exceeded limit {maxBytes.Value} bytes.");
                }

                memory.Write(buffer, 0, read);
            }

            return memory.ToArray();
        }

        private static bool IsImageContentTypeAllowed(string? contentType, HtmlWordExportOptions options) {
            if (!options.ValidateImageContentTypes || string.IsNullOrWhiteSpace(contentType)) {
                return true;
            }

            var normalized = NormalizeImageContentType(contentType!);
            if (options.AllowedImageContentTypes.Contains(normalized)) {
                return true;
            }

            return options.AllowedImageContentTypes.Contains("image/*")
                && normalized.StartsWith("image/", StringComparison.OrdinalIgnoreCase);
        }

        private static string NormalizeImageContentType(string contentType) {
            var normalized = contentType.Trim();
            int parameterIndex = normalized.IndexOf(';');
            if (parameterIndex >= 0) {
                normalized = normalized.Substring(0, parameterIndex).Trim();
            }

            return normalized;
        }

        private static void EnsureImageContentTypeAllowed(string? contentType, HtmlWordExportOptions options) {
            if (!IsImageContentTypeAllowed(contentType, options)) {
                throw new HtmlResourceContentTypeException($"Image content type '{contentType}' is not allowed.");
            }
        }

        private bool TryApplyImageSourcePolicy(string src, HtmlWordExportOptions options, WordParagraph? currentParagraph, WordHeaderFooter? headerFooter, WordDocument doc, string alt) {
            if (IsImageSourceAllowed(src, options, out var detail)) {
                return true;
            }

            AddDiagnostic(options, "image-resource-rejected-by-policy", "Image resource was skipped because its URI is not allowed by the current image policy.", src, new HtmlResourcePolicyException(detail));
            InsertAltText(currentParagraph, headerFooter, doc, alt);
            return false;
        }

        private static bool IsImageSourceAllowed(string src, HtmlWordExportOptions options, out string detail) {
            detail = string.Empty;

            if (src.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)) {
                return IsImageSchemeAllowed("data", options, out detail);
            }

            if (Uri.TryCreate(src, UriKind.Absolute, out var uri)) {
                if (!IsImageSchemeAllowed(uri.Scheme, options, out detail)) {
                    return false;
                }

                if (!uri.IsFile && options.AllowedImageHosts.Count > 0 && !options.AllowedImageHosts.Contains(uri.Host)) {
                    detail = $"Image host '{uri.Host}' is not allowed.";
                    return false;
                }

                return true;
            }

            if ((File.Exists(src) || IsRootedLocalPath(src)) && !IsImageSchemeAllowed(Uri.UriSchemeFile, options, out detail)) {
                return false;
            }

            return true;
        }

        private bool IsImageSourceAllowedForCurrentMode(string src, IHtmlImageElement img, HtmlWordExportOptions options, out string detail) {
            if (options.ImageProcessing == WordHtmlImageProcessingMode.EmbedDataUriOnly
                && !src.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)) {
                detail = "External image was skipped because only data URI images are enabled.";
                return false;
            }

            if (options.ImageProcessing == WordHtmlImageProcessingMode.LinkExternal
                && !src.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)
                && !HasExternalImageDimensionHints(img)) {
                detail = "External image link requires explicit width and height.";
                return false;
            }

            if (!IsImageSourceAllowed(src, options, out detail)) {
                return false;
            }

            if (src.StartsWith("data:", StringComparison.OrdinalIgnoreCase)
                && !src.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)) {
                detail = "Only image data URI candidates are supported.";
                return false;
            }

            if (src.StartsWith("data:image", StringComparison.OrdinalIgnoreCase)) {
                return IsDataImageCandidateAllowed(src, options, out detail);
            }

            return true;
        }

        private bool IsDataImageCandidateAllowed(string src, HtmlWordExportOptions options, out string detail) {
            detail = string.Empty;
            if (!HtmlImageDataUri.TryParse(src, out var dataUri)) {
                detail = "Image data URI could not be parsed.";
                return false;
            }

            if (!IsImageContentTypeAllowed(dataUri.MediaType, options)) {
                detail = $"Image data URI content type '{dataUri.MediaType}' is not allowed.";
                return false;
            }

            try {
                long estimatedBytes;
                if (dataUri.IsBase64) {
                    if (_imageCache.Values.Any(cache => cache.ContainsKey(src))) {
                        return true;
                    }

                    if (!dataUri.TryDecodeBytes(out byte[] bytes)) {
                        detail = "Image data URI could not be decoded.";
                        return false;
                    }

                    if (!TryIdentifyEmbeddableImageData(bytes, out var imageInfo, out detail)) {
                        return false;
                    }

                    if (dataUri.MediaType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase)
                        && !IsEmbeddableSvgBytes(bytes, out detail)) {
                        return false;
                    }

                    if (!IsIdentifiedImageContentTypeAllowed(imageInfo, options, out detail)) {
                        return false;
                    }

                    estimatedBytes = bytes.LongLength;
                } else {
                    if (!dataUri.MediaType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase)) {
                        detail = "Only SVG text data URI images are supported when the payload is not base64 encoded.";
                        return false;
                    }

                    if (!dataUri.TryDecodeText(out string svgText)) {
                        detail = "Image data URI text could not be decoded.";
                        return false;
                    }
                    if (!IsEmbeddableSvgText(svgText, out detail)) {
                        return false;
                    }

                    estimatedBytes = Encoding.UTF8.GetByteCount(svgText);
                }

                if (options.MaxImageBytes.HasValue && estimatedBytes > options.MaxImageBytes.Value) {
                    detail = $"Image data URI estimated size {estimatedBytes} bytes exceeds limit {options.MaxImageBytes.Value} bytes.";
                    return false;
                }

                if (options.MaxTotalImageBytes.HasValue && estimatedBytes > options.MaxTotalImageBytes.Value - _imageBytesUsed) {
                    detail = $"Image data URI estimated size {estimatedBytes} bytes exceeds remaining image byte budget.";
                    return false;
                }

                return true;
            } catch (UriFormatException ex) {
                detail = ex.Message;
                return false;
            } catch (FormatException ex) {
                detail = ex.Message;
                return false;
            }
        }

        private static bool IsEmbeddableImageData(byte[] bytes, out string detail) {
            return TryIdentifyEmbeddableImageData(bytes, out _, out detail);
        }

        private static bool TryIdentifyEmbeddableImageData(byte[] bytes, out OfficeImageInfo imageInfo, out string detail) {
            detail = string.Empty;
            if (!OfficeImageReader.TryIdentifyByContent(bytes, null, out imageInfo)) {
                detail = "Image data URI payload is not a supported image.";
                return false;
            }

            return true;
        }

        private static bool IsIdentifiedImageContentTypeAllowed(OfficeImageInfo imageInfo, HtmlWordExportOptions options, out string detail) {
            detail = string.Empty;
            if (IsImageContentTypeAllowed(imageInfo.ContentType, options)) {
                return true;
            }

            if (imageInfo.Format == OfficeImageFormat.Jpeg && IsImageContentTypeAllowed("image/jpg", options)) {
                return true;
            }

            detail = $"Image payload content type '{imageInfo.ContentType}' is not allowed.";
            return false;
        }

        private static bool IsEmbeddableSvgText(string svgText, out string detail) {
            detail = string.Empty;
            byte[] bytes = Encoding.UTF8.GetBytes(svgText);
            return IsEmbeddableSvgBytes(bytes, out detail);
        }

        private static bool IsEmbeddableSvgBytes(byte[] bytes, out string detail) {
            detail = string.Empty;
            if (!OfficeImageReader.TryIdentifyByContent(bytes, null, out var info) || info.Format != OfficeImageFormat.Svg) {
                detail = "SVG data URI payload is not a valid SVG image.";
                return false;
            }

            return true;
        }

        private bool TryProbeLocalImageCandidate(string source, HtmlWordExportOptions options) {
            if (!TryGetLocalImagePath(source, out string path)) {
                return false;
            }

            long reservedBytes = 0;
            try {
                reservedBytes = EnsureFileWithinImageLimits(path, options);
                byte[] bytes = File.ReadAllBytes(path);
                if (!IsEmbeddableImageData(bytes, out _)) {
                    return false;
                }

                return true;
            } catch (OperationCanceledException) {
                throw;
            } catch (Exception) {
                return false;
            } finally {
                ReleaseImageBytes(reservedBytes, options);
            }
        }

        private static bool IsRemoteEmbeddedImageSource(string source, HtmlWordExportOptions options) {
            if (options.ImageProcessing == WordHtmlImageProcessingMode.LinkExternal) {
                return false;
            }

            return Uri.TryCreate(source, UriKind.Absolute, out var uri)
                   && !uri.IsFile
                   && (uri.Scheme.Equals(Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase)
                       || uri.Scheme.Equals(Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase));
        }

        private static bool IsLocalEmbeddedImageSource(string source, HtmlWordExportOptions options) {
            if (options.ImageProcessing == WordHtmlImageProcessingMode.LinkExternal) {
                return false;
            }

            return TryGetLocalImagePath(source, out _);
        }

        private static bool TryGetLocalImagePath(string source, out string path) {
            path = string.Empty;
            if (Uri.TryCreate(source, UriKind.Absolute, out var uri)) {
                if (!uri.IsFile) {
                    return false;
                }

                path = uri.LocalPath;
                return true;
            }

            if (!File.Exists(source)) {
                return false;
            }

            path = source;
            return true;
        }

        private static bool HasExternalImageDimensionHints(IHtmlImageElement img) {
            if (img.DisplayWidth > 0 && img.DisplayHeight > 0) {
                return true;
            }

            return TryParsePixelValue(img.GetAttribute("width")).HasValue
                   && TryParsePixelValue(img.GetAttribute("height")).HasValue;
        }

        private static bool IsImageSchemeAllowed(string scheme, HtmlWordExportOptions options, out string detail) {
            if (options.AllowedImageUriSchemes.Contains(scheme)) {
                detail = string.Empty;
                return true;
            }

            detail = $"Image URI scheme '{scheme}' is not allowed.";
            return false;
        }

        private static bool IsRootedLocalPath(string src) {
            try {
                return Path.IsPathRooted(src);
            } catch (ArgumentException) {
                return false;
            }
        }

        private bool TryReserveImageBytes(long length, HtmlWordExportOptions options, string source) {
            try {
                ReserveImageBytes(length, options);
                return true;
            } catch (HtmlResourceTotalLimitException ex) {
                AddDiagnostic(options, "image-resource-budget-exceeded", "Image resource exceeded the configured total byte budget and was replaced with alt text when available.", source, ex);
                return false;
            }
        }

        private void ReserveImageBytes(long length, HtmlWordExportOptions options) {
            if (!options.MaxTotalImageBytes.HasValue) {
                return;
            }

            var remaining = options.MaxTotalImageBytes.Value - _imageBytesUsed;
            if (length > remaining) {
                throw new HtmlResourceTotalLimitException($"Image resource budget would reach {_imageBytesUsed + length} bytes, exceeding limit {options.MaxTotalImageBytes.Value} bytes.");
            }

            _imageBytesUsed += length;
        }

        private void ReleaseImageBytes(long length, HtmlWordExportOptions options) {
            if (length <= 0 || !options.MaxTotalImageBytes.HasValue) {
                return;
            }

            _imageBytesUsed = Math.Max(0, _imageBytesUsed - length);
        }

        private sealed class HtmlResourceLimitException : Exception {
            internal HtmlResourceLimitException(string message) : base(message) {
            }
        }

        private sealed class HtmlResourceTotalLimitException : Exception {
            internal HtmlResourceTotalLimitException(string message) : base(message) {
            }
        }

        private sealed class HtmlResourcePolicyException : Exception {
            internal HtmlResourcePolicyException(string message) : base(message) {
            }
        }

        private sealed class HtmlResourceContentTypeException : Exception {
            internal HtmlResourceContentTypeException(string message) : base(message) {
            }
        }

        // The accessible name of a drawing, or the words it shows.
        private string GetSvgDescription(IElement svg) {
            string? name = svg.GetAttribute("aria-label");
            if (string.IsNullOrWhiteSpace(name)) name = svg.Children.FirstOrDefault(child => child.LocalName == "title")?.TextContent;
            if (string.IsNullOrWhiteSpace(name)) name = GetShownSvgText(svg);
            return CollapseWhiteSpace(name!, noWrap: false).Trim();
        }

        private static readonly HashSet<string> _inlineSvgText = new(StringComparer.OrdinalIgnoreCase) {
            "tspan", "textPath", "a", "span", "b", "i", "u", "s", "em", "strong", "small", "sub", "sup", "code", "font", "mark"
        };

        private string GetShownSvgText(IElement svg) {
            var words = new StringBuilder();
            IElement? line = null;
            foreach (INode node in svg.Descendants()) {
                if (node is IElement { LocalName: "br" }) words.Append(' ');
                if (node is not IText { ParentElement: { } parent } text || _hiddenElements.Contains(parent)
                    || !text.Ancestors<IElement>().TakeWhile(ancestor => ancestor != svg).Any(ancestor => ancestor.LocalName is "text" or "foreignObject")) continue;
                IElement textLine = text.Ancestors<IElement>().First(ancestor => !_inlineSvgText.Contains(ancestor.LocalName));
                if (textLine != line) words.Append(' ');
                line = textLine;
                words.Append(text.Data);
            }
            return words.ToString();
        }

        private bool ProcessSvgElement(AngleSharp.Dom.IElement svg, WordDocument doc, WordSection section, HtmlWordExportOptions options, WordParagraph? currentParagraph, WordHeaderFooter? headerFooter) {
            double? width = null;
            double? height = null;
            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(svg.GetAttribute("width")?.Replace("px", string.Empty), NumberStyles.Float, CultureInfo.InvariantCulture, out double w)) width = w;
            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(svg.GetAttribute("height")?.Replace("px", string.Empty), NumberStyles.Float, CultureInfo.InvariantCulture, out double h)) height = h;

            var paragraph = currentParagraph ?? (headerFooter != null ? headerFooter.AddParagraph() : section.AddParagraph());
            long reservedBytes = 0;
            try {
                // HTML supplies the namespace implicitly, but the standalone Word image needs it in the XML.
                string markup = svg.OuterHtml;
                if (!svg.HasAttribute("xmlns")) {
                    markup = markup.Insert(4, " xmlns=\"http://www.w3.org/2000/svg\"");
                }
                if (!svg.HasAttribute("xmlns:xlink") && markup.IndexOf("xlink:", StringComparison.Ordinal) >= 0) {
                    markup = markup.Insert(4, " xmlns:xlink=\"http://www.w3.org/1999/xlink\"");
                }
                var svgByteCount = Encoding.UTF8.GetByteCount(markup);
                if (options.MaxImageBytes.HasValue && svgByteCount > options.MaxImageBytes.Value) {
                    AddDiagnostic(options, "image-resource-too-large", "Inline SVG exceeded the configured byte limit and was skipped.", "svg");
                    return false;
                }
                if (!TryReserveImageBytes(svgByteCount, options, "svg")) {
                    return false;
                }
                reservedBytes = svgByteCount;

                SvgHelper.AddSvg(paragraph, markup, width, height, GetSvgDescription(svg));
                reservedBytes = 0;
                return true;
            } catch (Exception ex) {
                ReleaseImageBytes(reservedBytes, options);
                AddDiagnostic(options, "inline-svg-embed-failed", "Inline SVG could not be embedded and was skipped.", "svg", ex);
                return false;
            }
        }
    }
}
