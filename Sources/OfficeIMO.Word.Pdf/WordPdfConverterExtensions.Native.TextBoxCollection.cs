
namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>Uses the same effective visibility owner before discovering any textbox payload.</summary>
    private static List<WordTextBox> GetNativeVisibleTextBoxes(WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs) {
        // Header and footer building blocks (grouped page numbers) keep their text in a text box
        // inside a shape group. Their text is what matters there, so read it like a plain text box.
        bool inHeaderFooter = paragraph.Node().Ancestors().Any(parent => parent.IsW("hdr") || parent.IsW("ftr"));
        return runs.Where(run => !IsNativeHiddenTextRun(run, paragraph))
            .SelectMany(run => inHeaderFooter ? run.NativeTextBoxes().Concat(run.NativeGroupTextBoxes()) : run.NativeTextBoxes())
            .ToList();
    }

    private static void RecordNativeCellTextBoxDiagnostic(WordParagraph paragraph,
        WordPdfExportOptions options, string source, WordSection? runningSection = null) {
        OfficeXmlNode node = paragraph.Node();
        if (node.Ancestor(WordXml.W, "tc").IsNone ||
            // A header or footer reports its boxes with the section that shows it.
            node.Ancestors().Any(parent => parent.IsW("footnote") || parent.IsW("endnote") || runningSection == null && (parent.IsW("hdr") || parent.IsW("ftr"))) ||
            IsNativeBarInMergeContinuation(paragraph)) return;
        List<WordParagraph> runs = GetNativeRuns(paragraph, includeInlineContentControls: true);
        IReadOnlyList<WordTextBox> boxes = GetNativeVisibleTextBoxes(paragraph, runs);
        // A group of a header or footer that stands in the line or floats in the cell draws the text of its own shapes, or reports what it leaves out.
        if (runningSection != null && paragraph._document.EquationOccurrences(node).Count == 0)
            boxes = boxes.Where(box => !IsNativeShapeGroupMember(box.ContentNode()) || box.DrawingNode() is not { Exists: true } drawing ||
                drawing.Child(WordXml.Wp, "inline").IsNone && !FloatsInNativeCell(paragraph._document, drawing)).ToList();
        if (boxes.Count == 0 || PlacesNativeCellTextBoxes(paragraph, boxes, options, runningSection) ||
            !options.DiagnosedCellTextBoxParagraphs.Add(node)) return;
        AddNativeExportWarning(options, "native-mixed-text-box-layout-approximated", source + " text box",
            "Table-cell text boxes use flattened inline text. Inner paragraph boundaries and formatting, anchored positioning, shape geometry, wrapping and pagination are approximated.");
    }
}
