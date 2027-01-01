namespace OfficeIMO.Pdf;

public static partial class PdfLogicalMarkdownExtensions {
    /// <summary>
    /// The pictures printed around or behind the body of the pages written so far, such as a logo, a side banner or a
    /// background. Each is embedded once; a picture among the text of a page is never one of them.
    /// </summary>
    private sealed class MarkdownPagePictures {
        private const double HeaderShare = 0.25D;
        private const double SideBannerShare = 0.5D;
        private const double BackgroundShare = 0.9D;

        private readonly Dictionary<(long X, long Y, long Width, long Height, int Length), List<byte[]>> _written = new();
        private PdfLogicalPage? _page;
        private (double Left, double Bottom, double Right, double Top)? _body;

        /// <summary>Returns whether an earlier picture has the same bytes in the same place, and remembers this one otherwise.</summary>
        internal bool IsRepeated(PdfLogicalPage page, PdfLogicalImage image, PdfImagePlacement placement, byte[] bytes) {
            (double x, double y, double width, double height) = PdfImagePlacementImportPolicy.GetVisibleGeometry(page, image, placement);
            PdfPageBox? box = page.Geometry.EffectiveBox;
            x -= box?.Left ?? 0D;
            y -= box?.Bottom ?? 0D;
            if (!IsOutsideBody(page, x, y, width, height)) return false;
            var key = (Round(x), Round(y), Round(width), Round(height), bytes.Length);
            // Left and right pages can alternate between two pictures in the same place.
            if (!_written.TryGetValue(key, out List<byte[]>? written)) _written.Add(key, written = new List<byte[]>(1));
            if (written.Exists(earlier => ReferenceEquals(earlier, bytes) || earlier.AsSpan().SequenceEqual(bytes))) return true;
            written.Add(bytes);
            return false;
        }

        private bool IsOutsideBody(PdfLogicalPage page, double x, double y, double width, double height) {
            if (!ReferenceEquals(_page, page)) {
                _page = page;
                _body = MeasureBody(page);
            }
            // Without body text nothing tells such a picture from the content of the page.
            if (_body is not { } body) return false;
            double pageWidth = page.Geometry.EffectiveBox?.Width ?? page.Width;
            double pageHeight = page.Geometry.EffectiveBox?.Height ?? page.Height;
            if (y >= body.Top && y >= pageHeight * (1D - HeaderShare)) return true;
            if (y + height <= body.Bottom && y + height <= pageHeight * HeaderShare) return true;
            // A small picture beside the text can be the icon of a list item or a note.
            if (height >= pageHeight * SideBannerShare && (x + width <= body.Left || x >= body.Right)) return true;
            return width >= pageWidth * BackgroundShare && height >= pageHeight * BackgroundShare;
        }

        private static (double Left, double Bottom, double Right, double Top)? MeasureBody(PdfLogicalPage page) {
            double left = double.MaxValue, bottom = double.MaxValue, right = double.MinValue, top = double.MinValue;
            foreach (PdfLogicalTextBlock block in page.TextBlocks) {
                if (block.Kind is PdfLogicalElementKind.Header or PdfLogicalElementKind.Footer) continue;
                left = Math.Min(left, block.XStart);
                right = Math.Max(right, block.XEnd);
                // An icon beside the first or last line stands within the height of its letters.
                bottom = Math.Min(bottom, block.BaselineY - Math.Max(1D, block.FontSize * 0.25D));
                top = Math.Max(top, block.BaselineY + Math.Max(1D, block.FontSize));
            }
            if (left > right) return null;
            PdfPageBox? box = page.Geometry.EffectiveBox;
            double x = box?.Left ?? 0D, y = box?.Bottom ?? 0D;
            return (left - x, bottom - y, right - x, top - y);
        }

        private static long Round(double value) => (long)Math.Round(value);
    }
}
