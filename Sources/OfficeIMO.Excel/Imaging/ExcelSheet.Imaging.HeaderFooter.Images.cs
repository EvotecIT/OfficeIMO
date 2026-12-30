using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const double HeaderFooterImagePadding = 4D;

        private static ExcelHeaderFooterImageInfo? SelectHeaderFooterImage(ExcelHeaderFooterImageInfo? image, string sectionText) =>
            image != null && HasHeaderFooterCode(sectionText, 'G') ? image : null;

        private static int ResolveHeaderFooterBandHeight(double imageHeightPoints, double scale) {
            double textHeight = HeaderFooterBandHeight * scale;
            double imageHeight = imageHeightPoints <= 0D
                ? 0D
                : PointsToPixels(imageHeightPoints, scale) + (HeaderFooterImagePadding * 2D * scale);
            return Math.Max(1, (int)Math.Ceiling(Math.Max(textHeight, imageHeight)));
        }

        private static void AddHeaderFooterImageDiagnostics(
            HeaderFooterTextChrome chrome,
            string source,
            List<OfficeDiagnostic> diagnostics) {
            int outOfRange = new[] { chrome.HeaderLeftImage, chrome.HeaderCenterImage, chrome.HeaderRightImage, chrome.FooterLeftImage, chrome.FooterCenterImage, chrome.FooterRightImage }
                .Count(static image => image is { IsOutOfRange: true });
            if (outOfRange > 0) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(OfficeDiagnosticSeverity.Warning, ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported,
                    outOfRange.ToString(CultureInfo.InvariantCulture) + " header/footer picture(s) were omitted because their size is larger than any drawing can have.", source));
            }
            if (chrome.HeaderLeftImage != null ||
                chrome.HeaderCenterImage != null ||
                chrome.HeaderRightImage != null ||
                chrome.FooterLeftImage != null ||
                chrome.FooterCenterImage != null ||
                chrome.FooterRightImage != null) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Information,
                    ExcelImageExportDiagnosticCodes.HeaderFooterImageApproximation,
                    "Worksheet header/footer images were rendered through the dependency-free image approximation path.",
                    source));
            }
        }

        private static void DrawHeaderFooterRasterImages(
            OfficeRasterCanvas canvas,
            HeaderFooterTextChrome chrome,
            bool isHeader,
            double bandTop,
            double bandHeight,
            OfficeTextZoneLayout zones,
            double scale,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic> diagnostics,
            string diagnosticSource,
            CancellationToken cancellationToken) {
            string section = diagnosticSource + (isHeader ? ":header-" : ":footer-");
            DrawHeaderFooterRasterImage(canvas, isHeader ? chrome.HeaderLeftImage : chrome.FooterLeftImage, zones.Left, bandTop, bandHeight, scale, OfficeAlignment.Left, options, diagnostics, section + "left-image", cancellationToken);
            DrawHeaderFooterRasterImage(canvas, isHeader ? chrome.HeaderCenterImage : chrome.FooterCenterImage, zones.Center, bandTop, bandHeight, scale, OfficeAlignment.Center, options, diagnostics, section + "center-image", cancellationToken);
            DrawHeaderFooterRasterImage(canvas, isHeader ? chrome.HeaderRightImage : chrome.FooterRightImage, zones.Right, bandTop, bandHeight, scale, OfficeAlignment.Right, options, diagnostics, section + "right-image", cancellationToken);
        }

        private static void DrawHeaderFooterRasterImage(
            OfficeRasterCanvas canvas,
            ExcelHeaderFooterImageInfo? image,
            OfficeTextZone zone,
            double bandTop,
            double bandHeight,
            double scale,
            OfficeAlignment alignment,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic> diagnostics,
            string diagnosticSource,
            CancellationToken cancellationToken) {
            if (image == null || image.IsOutOfRange) {
                return;
            }
            (double x, double y, double width, double height) = ResolveHeaderFooterImageBox(image, zone, bandTop, bandHeight, scale, alignment);
            using (canvas.PushClipRectangle(zone.X, bandTop, zone.Width, bandHeight)) {
                var drawingImage = new OfficeDrawingImage(image.Bytes, image.ContentType,
                    new OfficeImageProjection(new OfficeImagePlacement(x, y, width, height)));
                OfficeDrawingRasterRenderer.RenderImage(
                    canvas.WithTextShapingProfile(options.TextShapingProvider, options.TextShapingLanguage), drawingImage, 1D,
                    new OfficeRasterImageFallbackCodec(options.ImageCodec, diagnostics, diagnosticSource),
                    options.MaxRasterPixels, cancellationToken,
                    diagnosticSource: diagnosticSource, diagnosticSink: diagnostics);
            }
        }

        private static void AppendHeaderFooterSvgImages(
            StringBuilder builder,
            HeaderFooterTextChrome chrome,
            bool isHeader,
            double bandTop,
            double bandHeight,
            OfficeTextZoneLayout zones,
            double scale,
            IOfficeRasterImageCodec imageCodec,
            CancellationToken cancellationToken) {
            AppendHeaderFooterSvgImage(builder, isHeader ? chrome.HeaderLeftImage : chrome.FooterLeftImage, zones.Left, bandTop, bandHeight, scale, OfficeAlignment.Left, isHeader ? "header-left-image" : "footer-left-image", imageCodec, cancellationToken);
            AppendHeaderFooterSvgImage(builder, isHeader ? chrome.HeaderCenterImage : chrome.FooterCenterImage, zones.Center, bandTop, bandHeight, scale, OfficeAlignment.Center, isHeader ? "header-center-image" : "footer-center-image", imageCodec, cancellationToken);
            AppendHeaderFooterSvgImage(builder, isHeader ? chrome.HeaderRightImage : chrome.FooterRightImage, zones.Right, bandTop, bandHeight, scale, OfficeAlignment.Right, isHeader ? "header-right-image" : "footer-right-image", imageCodec, cancellationToken);
        }

        private static void AppendHeaderFooterSvgImage(
            StringBuilder builder,
            ExcelHeaderFooterImageInfo? image,
            OfficeTextZone zone,
            double bandTop,
            double bandHeight,
            double scale,
            OfficeAlignment alignment,
            string clipSuffix,
            IOfficeRasterImageCodec imageCodec,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (image == null || image.IsOutOfRange || !OfficeSvgImageRenderer.TryCreateDataUri(image.ContentType, image.Bytes, null, imageCodec, out string dataUri)) {
                return;
            }
            cancellationToken.ThrowIfCancellationRequested();

            (double x, double y, double width, double height) = ResolveHeaderFooterImageBox(image, zone, bandTop, bandHeight, scale, alignment);
            string clipId = "xl-header-footer-" + clipSuffix;
            OfficeSvgImageRenderer.AppendImageInViewport(
                builder,
                dataUri,
                new OfficeImageProjection(new OfficeImagePlacement(x, y, width, height)),
                clipId,
                new OfficeImagePlacement(zone.X, bandTop, zone.Width, bandHeight));
        }

        private static (double X, double Y, double Width, double Height) ResolveHeaderFooterImageBox(
            ExcelHeaderFooterImageInfo image,
            OfficeTextZone zone,
            double bandTop,
            double bandHeight,
            double scale,
            OfficeAlignment alignment) {
            double width = PointsToPixels(image.Width.ToPoints(), scale);
            double height = PointsToPixels(image.Height.ToPoints(), scale);
            double x = zone.X;
            if (alignment == OfficeAlignment.Center) {
                x = zone.AnchorX - (width / 2D);
            } else if (alignment == OfficeAlignment.Right) {
                x = zone.AnchorX - width;
            }

            double y = bandTop + Math.Max(0D, (bandHeight - height) / 2D);
            return (x, y, width, height);
        }

        private static double PointsToPixels(double points, double scale) =>
            Math.Max(1D, points * ImageExportDpi / 72D * scale);
    }
}
