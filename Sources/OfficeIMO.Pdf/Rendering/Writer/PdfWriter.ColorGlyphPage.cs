using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Resources of the page that content is written for. The picture of a color glyph becomes a decorative page image
    // drawn at its token, and a vector drawing one shared form; its text stays in the invisible, extractable run. Translucent palette colors share
    // one ExtGState per alpha with the page's other opacity states.
    private sealed class PageColorGlyphs : IColorGlyphPage {
        private readonly Func<LayoutResult.Page?> _page;
        private readonly Func<PdfCreateOptions> _options;

        internal PageColorGlyphs(Func<LayoutResult.Page?> page, Func<PdfCreateOptions> options) {
            _page = page;
            _options = options;
        }

        internal PageColorGlyphs(LayoutResult.Page page, PdfCreateOptions options) : this(() => page, () => options) {
        }

        public string? PlaceImage(OfficeBitmapGlyphImage image, OfficeTransform unitSquare) {
            LayoutResult.Page? page = _page();
            if (page == null) return null;
            OfficeDrawing? drawing = image.Drawing;
            OfficeImageInfo info = drawing != null
                ? new OfficeImageInfo(OfficeImageFormat.Svg, (int)Math.Ceiling(drawing.Width), (int)Math.Ceiling(drawing.Height))
                : OfficeImageReader.Identify(image.Png);
            if (drawing == null && info.Format != OfficeImageFormat.Png || info.Width <= 0 || info.Height <= 0) return null;
            // Bounds for consumers of the placement box, such as tagging: the transformed square's extent.
            double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
            foreach ((double u, double v) in new[] { (0D, 0D), (1D, 0D), (0D, 1D), (1D, 1D) }) {
                OfficePoint corner = unitSquare.TransformPoint(new OfficePoint(u, v));
                minX = Math.Min(minX, corner.X); maxX = Math.Max(maxX, corner.X);
                minY = Math.Min(minY, corner.Y); maxY = Math.Max(maxY, corner.Y);
            }
            var pageImage = new PageImage {
                Data = drawing == null ? image.Png : Array.Empty<byte>(), SvgDrawing = drawing, Info = info, X = minX, Y = minY, W = maxX - minX, H = maxY - minY,
                UnitSquareTransform = unitSquare, IsInlineDecoration = true, Interpolate = true
            };
            page.Images.Add(pageImage);
            pageImage.InlineDrawToken = AllocateInlineImageDrawToken(page);
            return pageImage.InlineDrawToken;
        }

        public string? AlphaState(double alpha) {
            LayoutResult.Page? page = _page();
            return page == null ? null : EnsureHeaderFooterGraphicsState(page, alpha, alpha);
        }

        public OfficeColor? Flatten(OfficeColor color) => _options() is { WritesOpaqueArtwork: true } options
            ? CompositeOverBackground(color, color.A / 255D, options.PdfXTransparencyBackground) : null;
    }
}
