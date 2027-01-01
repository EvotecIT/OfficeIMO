using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static OfficeLimitExceededException ImageLimit(WordPdfExportOptions? options) => new(OfficeLimitOwners.Word,
            nameof(WordPdfExportOptions.MaxImagesPerParagraph), options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph,
            message: "Word paragraph image count exceeds the PDF export limit.");

        private static IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun> CreateNativeFlowInlineImages(
            WordParagraph paragraph, IReadOnlyList<WordParagraph> runs, bool supported, WordPdfExportOptions? options,
            IReadOnlyDictionary<OfficeXmlNode, NativeInlineObjectLine>? lines, int preparedImages) {
            var images = new Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>();
            if (!supported) return images;
            // Main and note stories retain their imported overflow policy.
            // DrawingML running pictures use a picture-only exact-line clip.
            // Ordinary inline VML retains full paint in the same line box.
            // A text box shows a picture above its line too, except above the box's first line. Cells have their own route.
            OfficeXmlNode paragraphNode = paragraph.Node();
            bool ordinaryStoryParagraph = !paragraphNode.IsNone &&
                paragraphNode.Ancestor(WordXml.W, "tc").IsNone &&
                paragraphNode.Ancestor(WordXml.W, "txbxContent").IsNone;
            // The part of a paragraph beside a page or column break is a copy that stands in no story yet.
            bool allowFrameOverflow = ordinaryStoryParagraph && (paragraphNode.Parent.IsNone || paragraphNode.Ancestors().Any(story =>
                story.IsW("body") || story.IsW("footnote") || story.IsW("endnote")));
            bool clipToParagraphFragment = ordinaryStoryParagraph && paragraphNode.Ancestors().Any(story =>
                story.IsW("hdr") || story.IsW("ftr"));
            OfficeXmlNode textBox = paragraphNode.Ancestor(WordXml.W, "txbxContent");
            bool boxParagraph = textBox.Exists && paragraphNode.Parent == textBox;
            allowFrameOverflow |= boxParagraph;
            bool paintsAboveExactLine = PaintsNativePictureAboveLine(paragraphNode);
            if (!allowFrameOverflow && !runs.Any(run => IsNativeRenderableTextRun(run, paragraph))) {
                // A running paragraph with only a picture is a line of text, with the paragraph's line spacing.
                if (!clipToParagraphFragment) return images;
                allowFrameOverflow = true;
            }
            int limit = options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph;
            int count = preparedImages;
            foreach (WordParagraph run in runs) {
                if (IsNativeHiddenTextRun(run, paragraph)) continue;
                foreach (WordImage image in run.EnumerateImages()) {
                    options?.CancellationToken.ThrowIfCancellationRequested();
                    // The pictures of a group are counted where the group is drawn.
                    if (!image.VmlShapeNode().Ancestors().Any(ancestor => ancestor.Is(WordXml.V, "group")) && ++count > limit) throw ImageLimit(options);
                    OfficeXmlNode occurrence = image.OccurrenceNode();
                    bool inlineVml = (ordinaryStoryParagraph || boxParagraph) &&
                        IsNativeInlineVmlPicture(image.VmlShapeNode());
                    NativeInlineObjectLine line = default;
                    lines?.TryGetValue(occurrence, out line);
                    if ((GetNativeInlinePictureFrame(image.DrawingNode()).Exists || inlineVml) &&
                        !occurrence.Ancestors().Any(ancestor => ancestor.IsRunContentControl() && IsNativePictureControl(ancestor)) &&
                        occurrence.Ancestor(WordXml.W, "txbxContent").Equals(paragraphNode.Ancestor(WordXml.W, "txbxContent")) &&
                        TryCreateNativeFlowInlineImage(image, out PdfCore.PdfTextRun? inline, options,
                            options?.CancellationToken ?? default, allowFrameOverflow, clipToParagraphFragment && !inlineVml, paintsAboveExactLine, line))
                        images[occurrence] = inline!;
                }
            }
            return images;
        }
        /// <summary>Whether a picture or chart in an exact line shows above its paragraph: in a text box, but not in its first paragraph.</summary>
        private static bool PaintsNativePictureAboveLine(OfficeXmlNode paragraph) {
            OfficeXmlNode box = paragraph.Ancestor(WordXml.W, "txbxContent");
            return box.Exists && paragraph.Parent == box &&
                box.Elements().FirstOrDefault(element => element.IsW("p") || element.IsW("tbl") || element.IsW("sdt")) != paragraph;
        }

        private static bool TryCreateNativeFlowInlineImage(WordImage image, out PdfCore.PdfTextRun? inline, WordPdfExportOptions? options,
            System.Threading.CancellationToken cancellationToken, bool allowFrameOverflow, bool clipToParagraphFragment, bool paintsAboveExactLine, NativeInlineObjectLine line) {
            try {
                if (!allowFrameOverflow)
                    return TryCreateNativeCellInlineImage(image, out inline, options, cancellationToken: cancellationToken,
                        reportPreparationWarnings: false, clipToParagraphFragment: clipToParagraphFragment,
                        linkUri: GetNativeImageLink(image), line: line);
                inline = null;
                // The ordinary paragraph renderer owns unavailable-image diagnostics.
                // A successful probe still maps crop diagnostics through options.
                if (!TryPrepareNativeBodyImage(image, null, "flow inline image", out byte[] prepared,
                        cancellationToken: cancellationToken, svgFallbackReport: options)) return false;
                double width = image.Width?.ToPoints() ?? 144D;
                double height = image.Height?.ToPoints() ?? 144D;
                (double above, double below) = GetNativeInlineImageRoom(image, height, line);
                PdfCore.PdfImageStyle style = CreateNativeImageStyle(image, options, "inline image");
                style.ScaleDownToFit = false;
                inline = PdfCore.PdfTextRun.Inline(WithNativeInlineImageMargin(image, new PdfCore.PdfInlineImage(prepared, global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), style, global::OfficeIMO.OfficeLength.Points(below + ReadNativeInlinePosition(image.OccurrenceNode())),
                    linkUri: GetNativeImageLink(image)) {
                    AllowFrameOverflow = true,
                    PaintsAboveExactLine = paintsAboveExactLine,
                    SpaceAbove = above,
                    LeadingBelow = line.LeadingBelow,
                    LeadingWhenWrapped = line.WrappedLeading
                }));
                return true;
            } catch (Exception exception) when (exception is InvalidOperationException or OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch }) {
                // The ordinary image path owns unavailable/linked-image diagnostics.
                inline = null;
                return false;
            }
        }
    }
}
