using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static string? GetNativeImageLink(WordImage image) {
            Uri? uri = image.Hyperlink;
            if (uri == null && image.DrawingNode().FirstDescendantSkippingExtLst(WordXml.A, "hlinkClick").Attribute(WordXml.R, "id") is { } relationshipId &&
                !image.DrawingNode().AncestorOrSelf(WordXml.W, "p").IsNone) {
                uri = image.Paragraph.ExternalHyperlinkTarget(relationshipId);
            }

            return uri?.IsAbsoluteUri == true && OfficeDrawingLinkPolicy.TryNormalize(uri.AbsoluteUri, out string link)
                ? link : null;
        }

        // Word lays an inline picture out with its effect extent, the margin Word records around the
        // drawing for effects and for rounding the picture to whole pixels. The bottom extent lifts
        // the picture above the baseline, so it makes the line taller like the picture itself.
        private static double GetNativeInlineImageBottomExtent(WordImage image) =>
            GetNativeInlineEffectExtent(image.DrawingNode().Child(WordXml.Wp, "inline"), "b");

        /// <summary>
        /// The room above and below an inline picture: its effect extent, over the leading that it stands on. A picture
        /// lower than its line stands at the bottom of that line.
        /// </summary>
        private static (double Above, double Below) GetNativeInlineImageRoom(WordImage image, double height, NativeInlineObjectLine line) {
            double top = GetNativeInlineEffectExtent(image.DrawingNode().Child(WordXml.Wp, "inline"), "t"), bottom = GetNativeInlineImageBottomExtent(image);
            return (Math.Max(top, line.Height - height - bottom), bottom + line.Leading);
        }

        /// <summary>One side of an inline drawing's effect extent in points, or zero without a usable one.</summary>
        private static double GetNativeInlineEffectExtent(OfficeXmlNode inline, string side) {
            if (inline.IsNone) return 0D;
            long? extent = inline.Child(WordXml.Wp, "effectExtent").Int64Attr(side);
            return extent is > 0L and <= 12_700L * 1_584L ? extent.Value / 12_700D : 0D;
        }

        private static bool TryCreateNativeCellInlineImage(WordImage image, out PdfCore.PdfTextRun? run, WordPdfExportOptions? options = null,
            System.Threading.CancellationToken cancellationToken = default, bool reportPreparationWarnings = true,
            bool clipToParagraphFragment = false, string? linkUri = null, bool allowFrameOverflow = false, NativeInlineObjectLine line = default) {
            run = null;
            if (!TryPrepareNativeBodyImage(image, reportPreparationWarnings ? options : null, "table cell image", out byte[] prepared,
                    cancellationToken: options?.CancellationToken ?? cancellationToken, svgFallbackReport: options)) return false;
            double width = image.Width?.ToPoints() ?? 144D;
            double height = image.Height?.ToPoints() ?? 144D;
            (double above, double below) = GetNativeInlineImageRoom(image, height, line);
            run = PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineImage(prepared, global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height),
                CreateNativeImageStyle(image, options, "inline image"), baselineOffset: global::OfficeIMO.OfficeLength.Points(below),
                linkUri: linkUri) {
                ClipToParagraphFragment = clipToParagraphFragment,
                AllowFrameOverflow = allowFrameOverflow,
                SpaceAbove = above
            });
            return true;
        }
    }
}
