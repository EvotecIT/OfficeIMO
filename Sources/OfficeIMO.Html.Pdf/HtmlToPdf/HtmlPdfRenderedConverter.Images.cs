using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    private static bool AddImage(PdfCore.PdfPageCanvas canvas, HtmlRenderImage visual, PdfImageResourceCache imageResources, bool suppressLink) {
        PdfCore.PdfCanvasImageResource? imageResource = imageResources.GetOrCreate(
            visual.EncodedBytes, visual.ContentType);
        if (imageResource == null) return false;
        PdfCore.PdfImageStyle? style = visual.SourceCrop.HasCrop
            ? new PdfCore.PdfImageStyle {
                Crop = new global::OfficeIMO.OfficeImageSourceCrop(
                    visual.SourceCrop.Left,
                    visual.SourceCrop.Top,
                    visual.SourceCrop.Right,
                    visual.SourceCrop.Bottom)
            }
            : null;
        bool fragmentLink = !suppressLink && IsFragmentLink(visual.LinkUri);
        canvas.ImageShared(
            imageResource,
            visual.X * PointsPerCssPixel,
            visual.Y * PointsPerCssPixel,
            visual.Width * PointsPerCssPixel,
            visual.Height * PointsPerCssPixel,
            style,
            linkUri: suppressLink || fragmentLink ? null : visual.LinkUri,
            linkContents: suppressLink || visual.LinkUri == null || fragmentLink ? null : visual.Source,
            altText: string.IsNullOrWhiteSpace(visual.AltText) ? null : visual.AltText,
            logicalOrder: visual.SemanticSourceOrder);
        if (fragmentLink) {
            canvas.LinkToNamedDestination(
                MapNamedDestination(visual.LinkUri!.Substring(1)),
                global::OfficeIMO.OfficeLength.Points(visual.X * PointsPerCssPixel),
                global::OfficeIMO.OfficeLength.Points(visual.Y * PointsPerCssPixel),
                global::OfficeIMO.OfficeLength.Points(visual.Width * PointsPerCssPixel),
                global::OfficeIMO.OfficeLength.Points(visual.Height * PointsPerCssPixel),
                visual.Source);
        }
        return true;
    }

    private static void AddImagePattern(PdfCore.PdfPageCanvas canvas, HtmlRenderImagePattern visual, PdfImageResourceCache imageResources, CancellationToken cancellationToken) {
        PdfCore.PdfCanvasImageResource? imageResource = imageResources.GetOrCreate(
            visual.EncodedBytes, visual.ContentType);
        if (imageResource == null) return;
        OfficeImagePatternLayout pattern = visual.Pattern.Scale(PointsPerCssPixel);
        OfficeImagePlacement area = pattern.Area;
        canvas.SourceClip(area.X, area.Y, area.Width, area.Height, clipped => {
            foreach (OfficeImagePlacement tile in pattern.GetTilePlacements(visual.MaxTileCount)) {
                cancellationToken.ThrowIfCancellationRequested();
                clipped.ImageShared(imageResource, tile.X, tile.Y, tile.Width, tile.Height);
            }
        });
    }

    // Cache lifetime follows one export: a codec failure or a resource decision must not
    // leak into another export that uses different providers or limits.
    private const double DefaultEffectRasterDpi = 300D;

    internal sealed class PdfImageResourceCache {
        private readonly Dictionary<byte[], Dictionary<string, PreparedImage>> _resources = new();
        private readonly HashSet<PreparedImage> _reportedLosses = new();
        private readonly OfficeRasterDecodeOptions _decodeOptions;
        private PdfCore.PdfConversionReport? _conversionReport;

        private sealed class PreparedImage {
            internal PreparedImage(PdfCore.PdfCanvasImageResource? resource, string? frameLoss, OfficeRasterDecodeInfo? conversion) {
                Resource = resource;
                FrameLoss = frameLoss;
                OmittedContent = conversion?.OmittedContent;
                HdrToneMapped = conversion?.HdrToneMapped == true;
                ReducedFromBits = conversion?.ReducedFromBits ?? 0;
            }

            internal PdfCore.PdfCanvasImageResource? Resource { get; }
            internal string? FrameLoss { get; }
            internal string? OmittedContent { get; }
            internal bool HdrToneMapped { get; }
            internal int ReducedFromBits { get; }
        }

        internal IOfficeRasterImageCodec? ImageCodec => _decodeOptions.ImageCodec;
        internal long MaxPixels => _decodeOptions.MaxDecodedPixels;

        /// <summary>Raster scale, per CSS pixel, for paint that native PDF cannot carry.</summary>
        /// <remarks>Image export uses the output density (<see cref="OfficeImageExportOptions.Scale"/> 1 is 96 DPI); PDF output uses print density.</remarks>
        internal double EffectRasterScale { get; }

        internal PdfImageResourceCache(HtmlPdfExportOptions options) {
            EffectRasterScale = options.PreservesHtmlResourcePolicy
                ? options.Scale
                : DefaultEffectRasterDpi / HtmlRenderOptions.CssPixelsPerInch;
            // The version the document is written in, with the default that conversion applies when none was chosen.
            PdfCore.PdfCreateOptions output = PdfCore.PdfCreateOptions.CreateConversionSnapshot(options.PdfOptions);
            output.UseCompactFileFormByDefault();
            _decodeOptions = new OfficeRasterDecodeOptions {
                ImageCodec = options.ImageCodec,
                KeepDeepSamples = output.FileVersion >= PdfCore.PdfFileVersion.Pdf15,
                MaxDecodedPixels = System.Math.Min(options.MaxRasterPixels, 50_000_000L)
            };
        }

        private readonly Dictionary<OfficeShape, PdfCore.DrawingBlock> _shapeBlocks = new();

        /// <summary>Finds the block an earlier shape with the same descriptor and box was painted with.</summary>
        internal PdfCore.DrawingBlock? FindShapeBlock(HtmlRenderShape visual) =>
            _shapeBlocks.TryGetValue(visual.InnerShape, out PdfCore.DrawingBlock? block)
            && block.Drawing.Width == visual.Width && block.Drawing.Height == visual.Height ? block : null;

        /// <summary>Prepares a decorative block for a shape without a link and keeps it for the shapes that repeat it.</summary>
        internal PdfCore.DrawingBlock AddShapeBlock(HtmlRenderShape visual, OfficeDrawing drawing) {
            PdfCore.DrawingBlock block = PdfCore.PdfDocument.CreateDrawingBlock(drawing, OfficeAlignment.Left,
                spacingBefore: 0D, spacingAfter: 0D, new PdfCore.PdfDrawingStyle { Decorative = true },
                linkUri: null, linkContents: null, allowClippedOverflow: false, useDrawingSnapshot: true);
            _shapeBlocks[visual.InnerShape] = block;
            return block;
        }

        internal void BeginSection(PdfCore.PdfConversionReport conversionReport, CancellationToken cancellationToken) {
            _conversionReport = conversionReport;
            // Shapes repeat within a layout, so the chapters of a book do not keep each other's drawings.
            _shapeBlocks.Clear();
            _decodeOptions.CancellationToken = cancellationToken;
            _reportedLosses.Clear();
        }

        internal PdfCore.PdfCanvasImageResource? GetOrCreate(byte[] encodedBytes, string contentType) {
            _decodeOptions.CancellationToken.ThrowIfCancellationRequested();
            if (!_resources.TryGetValue(encodedBytes, out var byContentType)) {
                byContentType = new Dictionary<string, PreparedImage>(System.StringComparer.OrdinalIgnoreCase);
                _resources.Add(encodedBytes, byContentType);
            }
            if (!byContentType.TryGetValue(contentType, out PreparedImage? image)) {
                bool success = TryPrepare(encodedBytes, contentType, out byte[] prepared, out string? frameLoss, out OfficeRasterDecodeInfo? conversion);
                image = new PreparedImage(success ? PdfCore.PdfCanvasImageResource.Create(prepared) : null, frameLoss, conversion);
                byContentType.Add(contentType, image);
            }
            if ((image.FrameLoss != null || image.OmittedContent != null || image.HdrToneMapped || image.ReducedFromBits > 0) && _reportedLosses.Add(image)) {
                if (image.FrameLoss != null)
                    _conversionReport!.Add(new PdfCore.PdfConversionWarning(
                        "OfficeIMO.Html.Pdf", HtmlPdfDiagnosticCodes.ImageStaticFrameSelected, "html-image-resource",
                        image.FrameLoss, OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission));
                if (image.OmittedContent != null)
                    _conversionReport!.Add(new PdfCore.PdfConversionWarning(
                        "OfficeIMO.Html.Pdf", global::OfficeIMO.OfficeDiagnosticCodes.ImageSourceSvgPreviewLoss, "html-image-resource",
                        OfficeMetafileSvgConverter.DescribeOmission(image.OmittedContent), OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission));
                if (image.HdrToneMapped)
                    _conversionReport!.Add(new PdfCore.PdfConversionWarning(
                        "OfficeIMO.Html.Pdf", global::OfficeIMO.OfficeDiagnosticCodes.ContentApproximated, "html-image-resource",
                        OfficeRasterDecodeInfo.HdrToneMappedMessage, OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Approximation));
                if (image.ReducedFromBits > 0)
                    _conversionReport!.Add(new PdfCore.PdfConversionWarning(
                        "OfficeIMO.Html.Pdf", global::OfficeIMO.OfficeDiagnosticCodes.ContentApproximated, "html-image-resource",
                        OfficeDeepSamples.ReducedMessage(image.ReducedFromBits), OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.None));
            }
            return image.Resource;
        }

        private bool TryPrepare(byte[] bytes, string contentType, out byte[] pdfBytes, out string? frameLoss, out OfficeRasterDecodeInfo? conversion) {
            frameLoss = null;
            conversion = null;
            OfficeImageFormat format = OfficeImageInfo.FromContentType(contentType);
            string extension = OfficeImageInfo.GetDefaultExtension(format);
            if (OfficeImageReader.TryIdentify(bytes, extension, _decodeOptions.CancellationToken, out OfficeImageInfo identified))
                format = identified.Format;
            if (format == OfficeImageFormat.Png || format == OfficeImageFormat.Jpeg) {
                if (!OfficeRasterContainerInspector.TryInspectForDecode(
                        bytes, _decodeOptions, out var container, out _, out _, out _) ||
                    container == null || container.Format != format) {
                    pdfBytes = System.Array.Empty<byte>();
                    return false;
                }
                if (format == OfficeImageFormat.Png && (container.IsAnimated || container.Count > 1)) {
                    frameLoss = "The default static PNG image was retained; APNG animation and additional frames were discarded.";
                }
                pdfBytes = bytes;
                return true;
            }
            // The PDF writer draws a Windows metafile as vectors and reports what it leaves out.
            if (OfficeMetafileSvgConverter.TryConvertPreferred(bytes, _decodeOptions.ImageCodec, out pdfBytes, out _, _decodeOptions.CancellationToken)) return true;
            bool converted = OfficeImagePngConverter.TryConvertToPng(bytes, _decodeOptions, out pdfBytes, out var info);
            if (converted && (info.AnimationDiscarded || info.FramesOrPagesDiscarded)) {
                frameLoss = info.Diagnostic ?? "The first image frame was selected; additional frames or animation were discarded.";
            }
            if (converted) conversion = info;
            return converted;
        }
    }
}
