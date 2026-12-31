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
        /// The room above and below an inline picture: its effect extent. The top extent belongs to the picture's own
        /// frame; a picture lower than its line stands at the bottom of that line.
        /// </summary>
        private static (double Above, double Below) GetNativeInlineImageRoom(WordImage image, double height, NativeInlineObjectLine line) {
            double top = GetNativeInlineEffectExtent(image.DrawingNode().Child(WordXml.Wp, "inline"), "t"), bottom = GetNativeInlineImageBottomExtent(image);
            return (Math.Max(0D, line.Height - height - top - bottom), bottom);
        }

        /// <summary>One side of an inline drawing's effect extent in points, or zero without a usable one.</summary>
        private static double GetNativeInlineEffectExtent(OfficeXmlNode inline, string side) {
            if (inline.IsNone) return 0D;
            long? extent = inline.Child(WordXml.Wp, "effectExtent").Int64Attr(side);
            return extent is > 0L and <= 12_700L * 1_584L ? extent.Value / 12_700D : 0D;
        }

        /// <summary>How far the run of an inline object raises it above the baseline, or with a negative value lowers it.</summary>
        private static double ReadNativeInlinePosition(OfficeXmlNode node) =>
            ReadNativeTextPosition(node.Ancestor(WordXml.W, "r").WChild("rPr").WChild("position")) is { } position ? Math.Max(-1_584D, Math.Min(1_584D, position)) : 0D;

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
        private static List<PdfCore.PdfTextRun> StyleNativeInlinePictures(IEnumerable<(OfficeXmlNode Node, PdfCore.PdfTextRun Object)> pictures, WordParagraph run,
            NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap, bool drawnObjects = false) {
            // The text boxes of a group keep their own revisions, while the run takes the strike or underline of its own.
            OfficeXmlNode source = run.RunNode();
            WordParagraph styled = source.Exists && HoldsOnlyNativeTextBoxes(source) && source.Elements().LastOrDefault() is { Exists: true } content &&
                ApplyNativeTrackedChangeMarkup(source, content) is var marked && marked != source ? run._document.RunView(run.Node(), marked) : run;
            PdfCore.PdfTextRun style = CreateNativeCellTextRun(string.Empty, styled, tableStyleDefaults, nativeDefaults, nativeFontMap);
            // Word crosses a VML picture out like text, but through its middle. A deleted DrawingML picture has the strike where
            // text has it and a bar through its middle.
            // The strike of a chart, shape or group lies behind it, only a chart has the bar, and a VML shape has neither.
            bool deleted = IsNativeDeletedRevisionRun(run.RunNode());
            PdfCore.PdfInlineImageStrike Strike(OfficeXmlNode node) {
                if (!node.IsW("drawing") && node.Ancestor(WordXml.W, "drawing").IsNone)
                    return drawnObjects ? PdfCore.PdfInlineImageStrike.None : PdfCore.PdfInlineImageStrike.Middle;
                PdfCore.PdfInlineImageStrike strike = PdfCore.PdfInlineImageStrike.Text;
                if (drawnObjects) strike |= PdfCore.PdfInlineImageStrike.Behind;
                if (deleted && (!drawnObjects || EnumerateNativeCharts(run).Any(chart => chart.DrawingNode() == node))) strike |= PdfCore.PdfInlineImageStrike.Bar;
                return strike;
            }
            return pictures.Select(picture => picture.Object.InlineElement is PdfCore.PdfInlineImage image
                ? PdfCore.PdfTextRun.Inline(image.WithStrike(Strike(picture.Node)), style).WithLayoutAnchor(style.LayoutAnchor) : picture.Object).ToList();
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
            var inline = new PdfCore.PdfInlineImage(prepared, global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height),
                CreateNativeImageStyle(image, options, "inline image"), baselineOffset: global::OfficeIMO.OfficeLength.Points(below + ReadNativeInlinePosition(image.OccurrenceNode())),
                linkUri: linkUri) {
                ClipToParagraphFragment = clipToParagraphFragment,
                AllowFrameOverflow = allowFrameOverflow,
                SpaceAbove = above,
                LeadingBelow = line.Leading,
                LeadingWhenWrapped = line.WrappedLeading
            };
            run = PdfCore.PdfTextRun.Inline(allowFrameOverflow ? WithNativeInlineImageMargin(image, inline) : inline);
            return true;
        }
    }
}
