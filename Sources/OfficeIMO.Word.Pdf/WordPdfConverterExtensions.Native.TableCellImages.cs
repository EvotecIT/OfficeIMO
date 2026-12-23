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
        private static double GetNativeInlineImageBottomExtent(WordImage image) {
            long? bottom = image.DrawingNode().Child(WordXml.Wp, "inline").Child(WordXml.Wp, "effectExtent").Int64Attr("b");
            return bottom is > 0L and <= 12_700L * 1_584L ? bottom.Value / 12_700D : 0D;
        }

        // The other extents widen the picture's advance and move its top down, by at most the size of a large page.
        // Turned nearer to upright than to level, the picture lies in its line with its width and height exchanged.
        private static PdfCore.PdfInlineImage WithNativeInlineImageMargin(WordImage image, PdfCore.PdfInlineImage inline) {
            OfficeXmlNode extent = image.DrawingNode().Child(WordXml.Wp, "inline").Child(WordXml.Wp, "effectExtent");
            double Side(string name) => extent.Int64Attr(name) is long value and > 0L and <= 12_700L * 1_584L ? value / 12_700D : 0D;
            double angle = Math.Abs((image.Rotation ?? 0D) % 180D);
            double turn = angle is >= 45D and < 135D ? (inline.Width.ToPoints() - inline.Height.ToPoints()) / 2D : 0D;
            return inline.WithFrameMargin(Side("l") - turn, Side("t") + turn, Side("r") - turn, turn);
        }

        /// <summary>
        /// Gives inline pictures the font, colour, underline, strike and review markup of the run that holds them.
        /// </summary>
        private static List<PdfCore.PdfTextRun> StyleNativeInlinePictures(IEnumerable<PdfCore.PdfTextRun> pictures, WordParagraph run,
            NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            PdfCore.PdfTextRun style = CreateNativeCellTextRun(string.Empty, run, tableStyleDefaults, nativeDefaults, nativeFontMap);
            return pictures.Select(picture => picture.InlineElement is PdfCore.PdfInlineImage image
                ? PdfCore.PdfTextRun.Inline(image, style).WithLayoutAnchor(style.LayoutAnchor) : picture).ToList();
        }

        private static bool TryCreateNativeCellInlineImage(WordImage image, out PdfCore.PdfTextRun? run, WordPdfExportOptions? options = null,
            System.Threading.CancellationToken cancellationToken = default, bool reportPreparationWarnings = true,
            bool clipToParagraphFragment = false, string? linkUri = null, bool allowFrameOverflow = false) {
            run = null;
            if (!TryPrepareNativeBodyImage(image, reportPreparationWarnings ? options : null, "table cell image", out byte[] prepared,
                    cancellationToken: options?.CancellationToken ?? cancellationToken, svgFallbackReport: options)) return false;
            double width = image.Width?.ToPoints() ?? 144D;
            double height = image.Height?.ToPoints() ?? 144D;
            var inline = new PdfCore.PdfInlineImage(prepared, global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height),
                CreateNativeImageStyle(image, options, "inline image"), baselineOffset: global::OfficeIMO.OfficeLength.Points(GetNativeInlineImageBottomExtent(image)),
                linkUri: linkUri) {
                ClipToParagraphFragment = clipToParagraphFragment,
                AllowFrameOverflow = allowFrameOverflow
            };
            run = PdfCore.PdfTextRun.Inline(allowFrameOverflow ? WithNativeInlineImageMargin(image, inline) : inline);
            return true;
        }
    }
}
