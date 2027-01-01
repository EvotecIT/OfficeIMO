using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>True for a text box that stands in a line of a cell of a table in the body, a header or a footer.</summary>
    private static bool StandsInNativeCellLine(WordTextBox box) {
        if (!StandsInNativeLine(box)) return false;
        OfficeXmlNode cell = GetNativeDrawingOwner(box.DrawingNode(), "tc");
        return cell.Exists && cell.WChild("tcPr").WChild("textDirection").IsNone &&
            cell.Ancestors().Any(story => story.IsW("body") || story.IsW("hdr") || story.IsW("ftr"));
    }

    private static bool StandsInNativeLine(WordTextBox box) {
        OfficeXmlNode drawing = box.DrawingNode();
        return drawing.Exists && drawing.Child(WordXml.Wp, "inline").Exists && !IsNativeShapeGroupMember(box.ContentNode()) &&
            GetNativeDrawingRotation(box.ShapePropertiesNode()) == 0D;
    }

    /// <summary>Prepares the text boxes that stand between the words of a body paragraph, by their drawing.</summary>
    private static Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> CreateNativeInlineBodyTextBoxes(INativePdfFlow pdf, WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering notes,
        WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int imageCount) =>
        defaults.RunningContentContext == null && IsNativePlainBodyParagraph(paragraph) && CanPlaceNativeBodyTextBoxes(paragraph._document, options) &&
        paragraph.GetBodySection() is { } section && paragraph.Node().WChild("pPr").WChild("framePr").IsNone &&
        paragraph._document.EquationOccurrences(paragraph.Node()).Count == 0
            ? CreateNativeInlineTextBoxes(pdf, paragraph, runs, section, getMarker, notes, options, defaults, fontMap, ref imageCount)
            : new Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>();

    /// <summary>
    /// Prepares the text boxes that stand in the lines of a paragraph, by their drawing. Like Word, such a box is a drawing on
    /// the baseline of its line that lays out its own paragraphs. One that cannot be laid out so keeps all of them in the text.
    /// </summary>
    private static Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> CreateNativeInlineTextBoxes(INativePdfFlow pdf, WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, WordSection section, Func<WordParagraph, (int Level, string Marker)?>? getMarker, NativeNoteNumbering? notes,
        WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int imageCount) {
        var result = new Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>();
        if (getMarker == null || notes == null) return result;
        var boxes = CollectNativeInlineTextBoxes(paragraph, runs, section, options, pdf.PageSize, defaults.RunningContentContext != null);
        if (boxes.Count == 0) return result;
        Dictionary<OfficeXmlNode, NativeInlineObjectLine> lines = MeasureNativePictureLines(paragraph, runs, defaults, fontMap);
        foreach (var (drawing, box, frame) in boxes) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            lines.TryGetValue(drawing, out NativeInlineObjectLine line);
            result[drawing] = CreateNativeInlineTextBox(pdf, section, box, frame, drawing, line, getMarker, notes, options, defaults, fontMap, ref imageCount);
        }
        return result;
    }

    /// <summary>The text boxes that stand in the lines of a paragraph, or none when one of them cannot be laid out there.</summary>
    private static List<(OfficeXmlNode Drawing, WordTextBox Box, NativePlacedTextBoxFrame Frame)> CollectNativeInlineTextBoxes(WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, WordSection section, WordPdfExportOptions? options, OfficePageSize page, bool runningStory) {
        var boxes = new List<(OfficeXmlNode Drawing, WordTextBox Box, NativePlacedTextBoxFrame Frame)>();
        bool inCell = GetNativeDrawingOwner(paragraph.Node(), "tc").Exists;
        foreach (WordParagraph run in runs) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                if (!child.IsW("drawing") || child.Child(WordXml.Wp, "inline").IsNone || IsNativeShapeGroupDrawing(child)) continue;
                List<WordTextBox> own = CreateNativeRunContentView(run, new[] { child }).NativeTextBoxes().ToList();
                if (own.Count == 0) continue;
                if (own.Count > 1 || !(inCell ? StandsInNativeCellLine(own[0]) : StandsInNativeLine(own[0])) ||
                    !TryGetNativeCellTextBoxFrame(own[0], section, options, page, runningStory, out NativePlacedTextBoxFrame? frame))
                    return new List<(OfficeXmlNode, WordTextBox, NativePlacedTextBoxFrame)>();
                boxes.Add((child, own[0], frame!));
            }
        }
        return boxes;
    }

    private static PdfCore.PdfTextRun CreateNativeInlineTextBox(INativePdfFlow pdf, WordSection section, WordTextBox box, NativePlacedTextBoxFrame frame,
        OfficeXmlNode drawingNode, NativeInlineObjectLine line, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering notes,
        WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int imageCount) {
        double outline = GetNativePlacedTextBoxOutlineInset(CreateNativePlacedTextBoxDecoration(box, frame));
        double contentWidth = frame.Width - frame.LeftInset - frame.RightInset - 2D * outline;
        IReadOnlyList<PdfCore.IPdfBlock> blocks = CaptureNativeTextBoxBlocks(pdf, section, box, contentWidth, getMarker, notes, options, defaults, fontMap);
        // A box that resizes to fit its text takes the height of that text. In a higher box, rounder corners leave the text
        // less width and an ellipse leaves it less height, so the box is measured until neither changes.
        if (blocks.Count > 0 && GrowsNativeTextBoxWithText(box)) {
            for (int pass = 0; pass < 16 && fontMap.MeasureFlowHeight(blocks, contentWidth) is { } textHeight; pass++) {
                double height = frame.Height;
                frame = ResizeNativePlacedTextBox(box, frame, frame.Width, Math.Max(1D, textHeight + frame.TopInset + frame.BottomInset + 2D * outline));
                double width = frame.Width - frame.LeftInset - frame.RightInset - 2D * outline;
                if (!(width > 0D)) break;
                bool settled = Math.Abs(width - contentWidth) < .01D && Math.Abs(frame.Height - height) < .01D;
                contentWidth = width;
                if (settled) break;
            }
        }
        Func<OfficeShape, OfficeDrawing>? picture = PrepareNativeTextBoxPicture(box, frame, options, ref imageCount, out OfficeShape? pictureOutline);
        // The outline runs along the edge of the box, so the drawing holds its outer half as well.
        double outside = picture == null ? outline : 0D;
        OfficeDrawing drawing;
        if (picture != null) drawing = picture(pictureOutline!);
        else {
            drawing = new OfficeDrawing(frame.Width + 2D * outside, frame.Height + 2D * outside);
            if (CreateNativePlacedTextBoxDecoration(box, frame) is { } decoration) drawing.AddShape(decoration, outside, outside);
        }
        PdfCore.PdfCanvasFlowItem? content = null;
        double contentHeight = frame.Height - frame.TopInset - frame.BottomInset - 2D * outline;
        if (blocks.Count > 0)
            content = (PdfCore.PdfCanvasFlowItem)new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true).PlacedFlow(blocks,
                outside + frame.LeftInset + outline, outside + frame.TopInset + outline, contentWidth, Math.Max(1D, contentHeight),
                outside, outside, frame.Width, frame.Height, contentAlignment: GetNativeTextBoxContentAlignment(box)).Items[0];
        return CreateNativeInlineDrawingRun(drawing, drawingNode, line, content: content, outline: outside);
    }

    /// <summary>Finds the prepared text box that is all a run holds.</summary>
    private static bool TryGetNativeInlineTextBox(IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? boxes, WordParagraph run,
        out OfficeXmlNode drawing, out PdfCore.PdfTextRun? box) {
        drawing = default;
        box = null;
        if (boxes == null) return false;
        foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
            if (child.IsW("rPr")) continue;
            drawing = child;
            return child.HasDescendant(WordXml.W, "txbxContent") && !IsNativeShapeGroupDrawing(child) && boxes.TryGetValue(child, out box);
        }
        return false;
    }
}
