using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>True for a text box that stands in a line of a cell of a table in the body, a header or a footer.</summary>
    private static bool StandsInNativeCellLine(WordTextBox box) {
        OfficeXmlNode drawing = box.DrawingNode();
        if (drawing.IsNone || drawing.Child(WordXml.Wp, "inline").IsNone || IsNativeShapeGroupMember(box.ContentNode()) ||
            GetNativeDrawingRotation(box.ShapePropertiesNode()) != 0D) return false;
        OfficeXmlNode cell = GetNativeDrawingOwner(drawing, "tc");
        return cell.Exists && cell.WChild("tcPr").WChild("textDirection").IsNone &&
            cell.Ancestors().Any(story => story.IsW("body") || story.IsW("hdr") || story.IsW("ftr"));
    }

    /// <summary>
    /// Prepares the text boxes that stand in the lines of a cell paragraph, by their drawing. Like Word, such a box is a drawing on
    /// the baseline of its line that lays out its own paragraphs. One that cannot be laid out so keeps all of them in the text.
    /// </summary>
    private static Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> CreateNativeInlineCellTextBoxes(INativePdfFlow pdf, WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, WordSection section, Func<WordParagraph, (int Level, string Marker)?>? getMarker, NativeNoteNumbering? notes,
        WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int imageCount) {
        var result = new Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>();
        if (getMarker == null || notes == null) return result;
        var boxes = new List<(OfficeXmlNode Drawing, WordTextBox Box, NativePlacedTextBoxFrame Frame)>();
        bool runningStory = defaults.RunningContentContext != null;
        foreach (WordParagraph run in runs) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                if (!child.IsW("drawing") || child.Child(WordXml.Wp, "inline").IsNone || IsNativeShapeGroupDrawing(child)) continue;
                List<WordTextBox> own = CreateNativeRunContentView(run, new[] { child }).NativeTextBoxes().ToList();
                if (own.Count == 0) continue;
                if (own.Count > 1 || !StandsInNativeCellLine(own[0]) ||
                    !TryGetNativeCellTextBoxFrame(own[0], section, options, pdf.PageSize, runningStory, out NativePlacedTextBoxFrame? frame)) return result;
                boxes.Add((child, own[0], frame!));
            }
        }
        if (boxes.Count == 0) return result;
        Dictionary<OfficeXmlNode, NativeInlineObjectLine> lines = MeasureNativePictureLines(paragraph, runs, defaults, fontMap);
        foreach (var (drawing, box, frame) in boxes) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            lines.TryGetValue(drawing, out NativeInlineObjectLine line);
            result[drawing] = CreateNativeInlineTextBox(pdf, section, box, frame, drawing, line, getMarker, notes, options, defaults, fontMap, ref imageCount);
        }
        return result;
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
        OfficeDrawing drawing;
        if (picture != null) drawing = picture(pictureOutline!);
        else {
            drawing = new OfficeDrawing(frame.Width, frame.Height);
            if (CreateNativePlacedTextBoxDecoration(box, frame) is { } decoration) drawing.AddShape(decoration, 0D, 0D);
        }
        PdfCore.PdfCanvasFlowItem? content = null;
        double contentHeight = frame.Height - frame.TopInset - frame.BottomInset - 2D * outline;
        if (blocks.Count > 0)
            content = (PdfCore.PdfCanvasFlowItem)new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true).PlacedFlow(blocks,
                frame.LeftInset + outline, frame.TopInset + outline, contentWidth, Math.Max(1D, contentHeight),
                0D, 0D, frame.Width, frame.Height, contentAlignment: GetNativeTextBoxContentAlignment(box)).Items[0];
        return CreateNativeInlineDrawingRun(drawing, drawingNode, line, content: content);
    }

    /// <summary>Finds the prepared text box that is all a run holds.</summary>
    private static bool TryGetNativeInlineCellTextBox(Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>? boxes, WordParagraph run,
        out OfficeXmlNode drawing, out PdfCore.PdfTextRun? box) {
        drawing = default;
        box = null;
        if (boxes == null) return false;
        foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
            if (child.IsW("rPr")) continue;
            drawing = child;
            return boxes.TryGetValue(child, out box);
        }
        return false;
    }
}
