using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        private sealed class ImageImportContext {
            private const uint BaseZOrder = 251658240U;
            private readonly Dictionary<PdfCore.PdfImagePlacement, uint> _zOrders = new();
            private readonly ImageOverlapBudget _budget;

            internal ImageImportContext(PdfCore.PdfLogicalPage page, ImageOverlapBudget budget) {
                _budget = budget;
                int rank = 0;
                foreach (PdfCore.PdfImagePlacement placement in page.Images
                    .SelectMany(static image => image.Placements)
                    .OrderBy(static candidate => candidate.PaintOrder)
                    .ThenBy(static candidate => candidate.ObjectNumber)
                    .ThenBy(static candidate => candidate.ResourceName, StringComparer.Ordinal)) {
                    if (!_zOrders.ContainsKey(placement))
                        _zOrders.Add(placement, BaseZOrder + (uint)Math.Min(rank, (long)uint.MaxValue - BaseZOrder));
                    rank++;
                }
            }

            internal uint GetZOrder(PdfCore.PdfImagePlacement placement) =>
                _zOrders.TryGetValue(placement, out uint zOrder) ? zOrder : BaseZOrder;

            internal void ChargeOverlapComparison() {
                _budget.Charge();
            }
        }

        private sealed class ImageOverlapBudget {
            private readonly PdfWordExportOptions _options;
            private long _comparisons;

            internal ImageOverlapBudget(PdfWordExportOptions options) => _options = options;

            internal void Charge() {
                if ((_comparisons & 255L) == 0L) _options.CancellationToken.ThrowIfCancellationRequested();
                _comparisons++;
                if (_comparisons > _options.MaxImageTextOverlapComparisons)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxImageTextOverlapComparisons", _options.MaxImageTextOverlapComparisons, message: "PDF image/text overlap analysis exceeded the configured work limit.");
            }
        }

        private static bool ShouldQueueImage(
            PdfCore.PdfLogicalPage page,
            PdfCore.PdfLogicalImage image,
            PdfCore.PdfImagePlacement? placement,
            PdfWordExportOptions options) {
            PdfCore.PdfImagePlacementImportAssessment assessment =
                PdfCore.PdfImagePlacementImportPolicy.Analyze(page, image, placement, PdfCore.PdfImageRotationSupport.AnyAngle);
            if (assessment.IsSuppressed) {
                if (assessment.Disposition == PdfCore.PdfImagePlacementImportDisposition.SuppressUnplaced &&
                    options.WritesImagePlaceholders) {
                    return true;
                }

                ReportSuppressedImagePlacement(image, assessment, options);
                return false;
            }

            if (!assessment.CanImport && !options.WritesImagePlaceholders) {
                ReportUnsafeImagePlacement(image, assessment, options);
                return false;
            }

            return true;
        }

        private static bool AddImage(
            WordDocument document,
            PdfCore.PdfLogicalPage page,
            ImportItem item,
            bool sourcePageSizeApplied,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            ImageImportContext imageContext) {
            PdfCore.PdfLogicalImage image = item.Image!;
            PdfCore.PdfImagePlacement? placement = item.ImagePlacement;
            PdfCore.PdfImagePlacementImportAssessment assessment =
                PdfCore.PdfImagePlacementImportPolicy.Analyze(page, image, placement, PdfCore.PdfImageRotationSupport.AnyAngle);
            if (assessment.IsSuppressed) {
                ReportSuppressedImagePlacement(image, assessment, options);
                if (assessment.Disposition == PdfCore.PdfImagePlacementImportDisposition.SuppressUnplaced &&
                    options.WritesImagePlaceholders) {
                    AddImagePlaceholder(document, image, "no-visible-placement", options);
                    return true;
                }
                return false;
            }
            if (!assessment.CanImport) {
                ReportUnsafeImagePlacement(image, assessment, options);
                if (options.WritesImagePlaceholders) {
                    AddImagePlaceholder(document, image, "unsafe-placement-effects", options);
                    return true;
                }
                return false;
            }

            if (options.EmbedsImages && TryAddEmbeddedImage(document, page, item, assessment, sourcePageSizeApplied, options, navigation, imageContext)) {
                return true;
            }

            if (options.WritesImagePlaceholders) {
                if (!options.EmbedsImages) {
                    AddWarning(
                        options,
                        "pdf-image-placeholder",
                        "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                        "PDF image pixels were not imported; an editable text placeholder represents the omitted image resource.",
                        OfficeDiagnosticSeverity.Warning,
                        OfficeConversionLossKind.Omission,
                        new Dictionary<string, string> {
                            ["ResourceName"] = image.ResourceName,
                            ["MimeType"] = image.ContentType ?? string.Empty
                        });
                }
                AddImagePlaceholder(
                    document,
                    image,
                    options.EmbedsImages ? "unsupported-image-payload" : "image-import-disabled",
                    options);
                return true;
            }
            return false;
        }

        private static bool TryAddEmbeddedImage(
            WordDocument document,
            PdfCore.PdfLogicalPage page,
            ImportItem item,
            PdfCore.PdfImagePlacementImportAssessment assessment,
            bool sourcePageSizeApplied,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            ImageImportContext imageContext) {
            PdfCore.PdfLogicalImage image = item.Image!;
            PdfCore.PdfImagePlacement? placement = item.ImagePlacement;
            PdfCore.PdfExtractedImage source = image.SourceImage;
            if (!source.IsImageFile || source.Bytes.Length == 0) {
                AddImageSkippedWarning(image, "PDF image stream is not exposed as a complete image file payload.");
                return false;
            }
            if (string.Equals(source.ContentType, "image/j2c", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(source.FileExtension?.TrimStart('.'), "j2c", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(source.FileExtension?.TrimStart('.'), "j2k", StringComparison.OrdinalIgnoreCase)) {
                AddImageSkippedWarning(image, "Raw JPEG 2000 codestreams are not supported by the Word image-part format.");
                return false;
            }

            string extension = assessment.Crop == null ? ResolveImageExtension(source) : "png";
            if (string.IsNullOrWhiteSpace(extension)) {
                AddImageSkippedWarning(image, "PDF image file extension could not be resolved for Word embedding.");
                return false;
            }
            if (!PdfCore.PdfImagePlacementImportPolicy.TryGetVisibleImagePayload(image, assessment, out byte[] imageBytes, out _, out _)) {
                AddImageSkippedWarning(image, "The visible part of the clipped PDF image could not be decoded for cropping.");
                return false;
            }

            string fileName = BuildImageFileName(image, extension);
            double? width = null;
            double? height = null;
            (double visibleX, double visibleY, double visibleWidth, double visibleHeight) = placement == null
                ? (0D, 0D, 0D, 0D)
                : assessment.GetVisibleBounds(placement);
            PdfCore.PdfImagePlacementFrame frame = placement == null ? default : PdfCore.PdfImagePlacementImportPolicy.GetFrame(page, placement, assessment);
            if (options.KeepsImageSourceSize && placement != null && visibleWidth > 0 && visibleHeight > 0) {
                width = PdfPointsToWordPixels(frame.Width);
                height = PdfPointsToWordPixels(frame.Height);
            }

            WordParagraph? imageParagraph = null;
            try {
                using var stream = new MemoryStream(imageBytes);
                imageParagraph = document.AddParagraph();
                ApplyCompactSpacing(imageParagraph);
                string description = GetImageAlternativeText(image, placement);
                WordImage embeddedImage;
                bool canFloat = sourcePageSizeApplied && placement != null && page.RotationDegrees == 0;
                bool hasOverlappingTextBefore = false;
                bool hasOverlappingTextAfter = false;
                if (canFloat) {
                    GetOverlappingTextPaintOrder(
                        page,
                        placement!,
                        imageContext,
                        out hasOverlappingTextBefore,
                        out hasOverlappingTextAfter);
                }
                // Reflowed text cannot avoid a page-anchored image, so only images painted behind source
                // text keep their page position unless the caller asked for positioned placement.
                bool floatImage = canFloat && (options.PositionsImages || hasOverlappingTextAfter);
                if (floatImage) {
                    imageParagraph.LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(0.05));
                    PdfCore.PdfSelectionQuad visual = page.MapUserSpaceRectangleToVisual(
                        visibleX,
                        visibleY,
                        visibleX + visibleWidth,
                        visibleY + visibleHeight);
                    WordTextWrapping wrapping = hasOverlappingTextAfter
                        ? WordTextWrapping.BehindText
                        : WordTextWrapping.InFrontOfText;
                    if (hasOverlappingTextBefore && hasOverlappingTextAfter) {
                        AddWarning(
                            options,
                            "pdf-image-text-paint-order-approximated",
                            "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                            "The PDF image is painted between overlapping text spans. Word can place a floating image only in front of or behind the complete text layer, so the original interleaving was approximated.",
                            OfficeDiagnosticSeverity.Warning,
                            OfficeConversionLossKind.Approximation,
                            new Dictionary<string, string> {
                                ["ResourceName"] = image.ResourceName,
                                ["ImagePaintOrder"] = placement!.PaintOrder.ToString(CultureInfo.InvariantCulture)
                            });
                    }
                    embeddedImage = imageParagraph.AddImage(stream, (width is { } imageLength1 ? OfficeIMO.OfficeLength.Pixels(imageLength1) : (OfficeIMO.OfficeLength? )null), (height is { } imageLength2 ? OfficeIMO.OfficeLength.Pixels(imageLength2) : (OfficeIMO.OfficeLength? )null), new OfficeIMO.Word.WordImageOptions { FileName = fileName, Wrapping = wrapping, AltText = description });
                    embeddedImage.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                    embeddedImage.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
                    embeddedImage.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(PdfPointsToEmu((visual.Left + visual.Right - (frame.IsOnItsSide ? frame.Height : frame.Width)) / 2D));
                    embeddedImage.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(PdfPointsToEmu((visual.Top + visual.Bottom - (frame.IsOnItsSide ? frame.Width : frame.Height)) / 2D));
                    embeddedImage.ZOrder = imageContext.GetZOrder(placement!);
                } else {
                    embeddedImage = imageParagraph.AddImage(stream, (width is { } imageLength3 ? OfficeIMO.OfficeLength.Pixels(imageLength3) : (OfficeIMO.OfficeLength? )null), (height is { } imageLength4 ? OfficeIMO.OfficeLength.Pixels(imageLength4) : (OfficeIMO.OfficeLength? )null), new OfficeIMO.Word.WordImageOptions { FileName = fileName, AltText = description });
                }
                if (placement != null) {
                    if (frame.Rotation != 0D) embeddedImage.Rotation = frame.Rotation;
                    embeddedImage.HorizontalFlip = frame.FlipHorizontal;
                    embeddedImage.VerticalFlip = frame.FlipVertical;
                }
                ApplyImagePlacementEffects(embeddedImage, image, assessment, options);
                if (item.Link != null && TryResolveWordLinkTarget(item.Link, options, navigation, out WordLinkTarget target) && target.IsUri) {
                    embeddedImage.Hyperlink = target.Uri;
                    item.IsPictureLinked = true;
                    ReportReconstructedLink(item.Link, target, string.Empty, options);
                }
                AddWarning(
                    options,
                    "pdf-image-embedded",
                    "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                    "PDF image content was embedded as a native Word image.",
                    OfficeDiagnosticSeverity.Information,
                    new Dictionary<string, string> {
                        ["ResourceName"] = image.ResourceName,
                        ["Width"] = image.Width.ToString(CultureInfo.InvariantCulture),
                        ["Height"] = image.Height.ToString(CultureInfo.InvariantCulture),
                        ["MimeType"] = image.ContentType ?? string.Empty,
                        ["PlacementWidth"] = placement?.Width.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
                        ["PlacementHeight"] = placement?.Height.ToString(CultureInfo.InvariantCulture) ?? string.Empty
                    });
                return true;
            } catch (Exception ex) when (ex is ArgumentException || ex is InvalidDataException || ex is InvalidOperationException || ex is OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch } || ex is NotSupportedException) {
                imageParagraph?.Remove();
                AddImageSkippedWarning(image, "Word image embedding rejected the extracted PDF image payload: " + ex.Message);
                return false;
            }

            void AddImageSkippedWarning(PdfCore.PdfLogicalImage skippedImage, string message) {
                AddWarning(
                    options,
                    "pdf-image-embedding-skipped",
                    "Page " + skippedImage.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                    message,
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["ResourceName"] = skippedImage.ResourceName,
                        ["MimeType"] = skippedImage.ContentType ?? string.Empty,
                        ["IsImageFile"] = skippedImage.SourceImage.IsImageFile ? "true" : "false"
                    });
            }
        }

        /// <summary>
        /// Places a vector drawing (a chart) as a picture of its page region. Its labels are part of the picture, so
        /// they are not imported again as loose paragraphs.
        /// </summary>
        private static bool AddVectorFigure(WordDocument document, PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalVectorFigure figure, PdfWordExportOptions options) {
            string location = "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/VectorFigure";
            byte[]? png = figure.RenderPng(Math.Max(1D, Math.Min(4D, options.PageImages.Scale * 96D / 72D)));
            if (png == null || png.Length == 0) {
                AddWarning(options, "pdf-vector-figure-omitted", location,
                    "A vector drawing (such as a chart) could not be rendered and was not imported; its labels were kept as text.",
                    OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission);
                return false;
            }
            WordParagraph paragraph = document.AddParagraph();
            ApplyCompactSpacing(paragraph);
            string description = string.Join(" ", figure.Labels.Select(static label => label.Text.Trim()).Where(static text => text.Length > 0));
            using var stream = new MemoryStream(png);
            paragraph.AddImage(stream, OfficeLength.Points(figure.Width), OfficeLength.Points(figure.Height), new WordImageOptions { FileName = "vector-figure-p" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + ".png", AltText = description });
            AddWarning(options, "pdf-vector-figure-rasterized", location,
                "A vector drawing (such as a chart) was placed as a picture of its page region; its shapes and labels are not editable.",
                OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Approximation,
                new Dictionary<string, string> {
                    ["PrimitiveCount"] = figure.PrimitiveCount.ToString(CultureInfo.InvariantCulture),
                    ["LabelCount"] = figure.Labels.Count.ToString(CultureInfo.InvariantCulture)
                });
            return true;
        }

        /// <summary>
        /// Uses the source alternative text or the detected figure caption. Internal resource names describe nothing to
        /// a reader, so an image without either gets an empty description rather than a synthetic one.
        /// </summary>
        internal static string GetImageAlternativeText(PdfCore.PdfLogicalImage image, PdfCore.PdfImagePlacement? placement) =>
            ToWordText(PdfCore.PdfImagePlacementImportPolicy.GetAlternativeText(image, placement));

        private static void GetOverlappingTextPaintOrder(
            PdfCore.PdfLogicalPage page,
            PdfCore.PdfImagePlacement placement,
            ImageImportContext imageContext,
            out bool hasBefore,
            out bool hasAfter) {
            hasBefore = false;
            hasAfter = false;
            double imageLeft = placement.X;
            double imageRight = placement.X + placement.Width;
            double imageBottom = placement.Y;
            double imageTop = placement.Y + placement.Height;
            for (int blockIndex = 0; blockIndex < page.TextBlocks.Count; blockIndex++) {
                IReadOnlyList<PdfCore.PdfTextSpan> spans = page.TextBlocks[blockIndex].Spans;
                for (int spanIndex = 0; spanIndex < spans.Count; spanIndex++) {
                    imageContext.ChargeOverlapComparison();
                    PdfCore.PdfTextSpan span = spans[spanIndex];
                    if (!span.IsVisible || string.IsNullOrEmpty(span.Text)) {
                        continue;
                    }

                    double radians = span.RotationDegrees * Math.PI / 180D;
                    double advance = span.Advance;
                    if (advance == 0D) {
                        advance = Math.Max(1D, span.FontSize * 0.55D * span.Text.Length);
                    }
                    double directionX = Math.Cos(radians);
                    double directionY = Math.Sin(radians);
                    double normalX = -directionY;
                    double normalY = directionX;
                    double endX = span.X + advance * directionX;
                    double endY = span.Y + advance * directionY;
                    double ascent = Math.Max(1D, span.FontSize * 0.8D);
                    double descent = Math.Max(0.25D, span.FontSize * 0.2D);
                    double startTopX = span.X + normalX * ascent;
                    double startTopY = span.Y + normalY * ascent;
                    double startBottomX = span.X - normalX * descent;
                    double startBottomY = span.Y - normalY * descent;
                    double endTopX = endX + normalX * ascent;
                    double endTopY = endY + normalY * ascent;
                    double endBottomX = endX - normalX * descent;
                    double endBottomY = endY - normalY * descent;
                    double textLeft = Math.Min(Math.Min(startTopX, startBottomX), Math.Min(endTopX, endBottomX));
                    double textRight = Math.Max(Math.Max(startTopX, startBottomX), Math.Max(endTopX, endBottomX));
                    double textBottom = Math.Min(Math.Min(startTopY, startBottomY), Math.Min(endTopY, endBottomY));
                    double textTop = Math.Max(Math.Max(startTopY, startBottomY), Math.Max(endTopY, endBottomY));
                    if (textRight > imageLeft && textLeft < imageRight &&
                        textTop > imageBottom && textBottom < imageTop) {
                        if (span.PaintOrder > placement.PaintOrder) {
                            hasAfter = true;
                        } else {
                            hasBefore = true;
                        }
                        if (hasBefore && hasAfter) return;
                    }
                }
            }
        }

        private static void ApplyImagePlacementEffects(
            WordImage embeddedImage,
            PdfCore.PdfLogicalImage image,
            PdfCore.PdfImagePlacementImportAssessment assessment,
            PdfWordExportOptions options) {
            if (assessment.HasNonDefaultOpacity) {
                embeddedImage.Transparency = assessment.MappedTransparencyPercent;
                bool opacityIsOmitted = assessment.MappedOpacityIsOmitted;
                AddWarning(
                    options,
                    "pdf-image-opacity-mapped",
                    "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                    opacityIsOmitted
                        ? "PDF image opacity was below Word picture-transparency precision, so the image was made fully transparent."
                        : "PDF image opacity was mapped to native Word picture transparency.",
                    opacityIsOmitted
                        ? OfficeDiagnosticSeverity.Warning
                        : OfficeDiagnosticSeverity.Information,
                    opacityIsOmitted ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.None,
                    new Dictionary<string, string> {
                        ["ResourceName"] = image.ResourceName,
                        ["Opacity"] = assessment.Opacity.ToString("R", CultureInfo.InvariantCulture),
                        ["MappedTransparencyPercent"] = assessment.MappedTransparencyPercent.ToString(CultureInfo.InvariantCulture)
                    });
            }
            if (assessment.HasNonNormalBlendMode) {
                AddWarning(
                    options,
                    "pdf-image-blend-mode-approximated",
                    "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                    "Word does not reproduce the PDF image blend mode; the safely visible image pixels were embedded with normal compositing.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Approximation,
                    new Dictionary<string, string> {
                        ["ResourceName"] = image.ResourceName,
                        ["BlendMode"] = assessment.BlendMode.ToString()
                    });
            }
        }

        private static void ReportSuppressedImagePlacement(
            PdfCore.PdfLogicalImage image,
            PdfCore.PdfImagePlacementImportAssessment assessment,
            PdfWordExportOptions options) {
            string code = assessment.Disposition switch {
                PdfCore.PdfImagePlacementImportDisposition.SuppressInvisible => "pdf-invisible-image-placement-suppressed",
                PdfCore.PdfImagePlacementImportDisposition.SuppressOutsideVisibleArea => "pdf-non-visible-image-placement-suppressed",
                _ => "pdf-unplaced-image-resource-not-embedded"
            };
            string message = assessment.Disposition switch {
                PdfCore.PdfImagePlacementImportDisposition.SuppressInvisible =>
                    "A fully transparent PDF image placement was suppressed instead of exposing its raw image pixels.",
                PdfCore.PdfImagePlacementImportDisposition.SuppressOutsideVisibleArea =>
                    "A PDF image placement with no visible page intersection was suppressed instead of exposing its raw image pixels.",
                _ => "An extracted image resource without a visible page placement was not embedded as raw pixels."
            };
            AddWarning(
                options,
                code,
                "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                message,
                OfficeDiagnosticSeverity.Information,
                OfficeConversionLossKind.None,
                new Dictionary<string, string> { ["ResourceName"] = image.ResourceName });
        }

        private static void ReportUnsafeImagePlacement(
            PdfCore.PdfLogicalImage image,
            PdfCore.PdfImagePlacementImportAssessment assessment,
            PdfWordExportOptions options) {
            (string code, string message) = assessment.Disposition switch {
                PdfCore.PdfImagePlacementImportDisposition.OmitClippedPixels => (
                    "pdf-image-clip-not-safely-editable",
                    "The raw PDF image was not embedded because its clip hides source pixels that an editable Word picture could reveal."),
                PdfCore.PdfImagePlacementImportDisposition.OmitSoftMask => (
                    "pdf-image-placement-soft-mask-not-safely-editable",
                    "The raw PDF image was not embedded because its placement soft mask cannot be reproduced safely as an editable Word picture."),
                PdfCore.PdfImagePlacementImportDisposition.OmitUnsupportedBlendMode => (
                    "pdf-image-unsupported-blend-mode-not-safely-editable",
                    "The raw PDF image was not embedded because its unsupported PDF blend mode cannot be reproduced safely as an editable Word picture."),
                PdfCore.PdfImagePlacementImportDisposition.OmitUnsupportedPaintEffect => (
                    "pdf-image-paint-effect-not-safely-editable",
                    "The raw PDF image was not embedded because its PDF paint effect cannot be reproduced safely as an editable Word picture."),
                PdfCore.PdfImagePlacementImportDisposition.OmitUnsupportedTransform => (
                    "pdf-image-transform-not-safely-editable",
                    "The raw PDF image was not embedded because its shear, or a clip across its rotated sides, cannot be reproduced safely as an editable Word picture."),
                PdfCore.PdfImagePlacementImportDisposition.OmitUnappliedDecode => (
                    "pdf-image-decode-not-safely-editable",
                    "The raw PDF image was not embedded because its PDF decode mapping is not represented by the extracted JPEG 2000 payload."),
                _ => (
                    "pdf-image-transparency-mask-not-resolved",
                    "The raw PDF image was not embedded because its unresolved transparency mask could hide source pixels that an editable Word picture would reveal.")
            };
            AddWarning(
                options,
                code,
                "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                message,
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission,
                new Dictionary<string, string> {
                    ["ResourceName"] = image.ResourceName,
                    ["MimeType"] = image.ContentType ?? string.Empty,
                    ["MaskKind"] = image.SourceImage.TransparencyMaskKind ?? string.Empty
                });
        }

        private static void AddImagePlaceholder(
            WordDocument document,
            PdfCore.PdfLogicalImage image,
            string reason,
            PdfWordExportOptions options) {
            string text = "[PDF image: page "
                + image.PageNumber.ToString(CultureInfo.InvariantCulture)
                + ", resource "
                + image.ResourceName
                + ", "
                + image.Width.ToString(CultureInfo.InvariantCulture)
                + "x"
                + image.Height.ToString(CultureInfo.InvariantCulture)
                + (image.ContentType == null ? string.Empty : ", " + image.ContentType)
                + ", "
                + reason
                + "]";
            WordParagraph paragraph = document.AddParagraph(ToWordText(text)).Italic();
            ApplySourceParagraphSpacing(paragraph, options);
        }

        private static string ResolveImageExtension(PdfCore.PdfExtractedImage image) {
            if (!string.IsNullOrWhiteSpace(image.FileExtension)) {
                return image.FileExtension!.TrimStart('.');
            }

            switch (image.ContentType?.ToLowerInvariant()) {
                case "image/jpeg":
                    return "jpg";
                case "image/png":
                    return "png";
                case "image/gif":
                    return "gif";
                case "image/bmp":
                    return "bmp";
                case "image/tiff":
                    return "tif";
                default:
                    return string.Empty;
            }
        }

        private static string BuildImageFileName(PdfCore.PdfLogicalImage image, string extension) {
            string resourceName = string.IsNullOrWhiteSpace(image.ResourceName) ? "image" : image.ResourceName;
            var safe = new char[resourceName.Length];
            for (int i = 0; i < resourceName.Length; i++) {
                char ch = resourceName[i];
                safe[i] = char.IsLetterOrDigit(ch) || ch == '-' || ch == '_' ? ch : '_';
            }

            return "pdf-page-"
                + image.PageNumber.ToString(CultureInfo.InvariantCulture)
                + "-"
                + new string(safe)
                + "."
                + extension;
        }

        private static double PdfPointsToWordPixels(double points) => points * 96D / 72D;

        private static long PdfPointsToEmu(double points) => checked((long)Math.Round(points * 12_700D));
    }
}
