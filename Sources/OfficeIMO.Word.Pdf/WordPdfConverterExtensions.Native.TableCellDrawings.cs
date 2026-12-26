using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>The drawings a cell paragraph floats, and how many pictures its groups hold.</summary>
    private sealed record NativeCellDrawings(PdfCore.PdfCanvasBlock Canvas, HashSet<OfficeXmlNode> Drawings, int GroupImages);

    /// <summary>
    /// Prepares the text boxes, shapes, groups and pictures that float in a cell. Word places them from the edge of the
    /// cell's content and the top of their paragraph. The row makes room only for those the text wraps around.
    /// </summary>
    private static Dictionary<OfficeXmlNode, NativeCellDrawings> CreateNativeCellDrawings(INativePdfFlow pdf, WordTableCell cell,
        Func<WordParagraph, (int Level, string Marker)?>? getMarker, NativeNoteNumbering? notes, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fontMap, bool placesTextBoxes = true) {
        var result = new Dictionary<OfficeXmlNode, NativeCellDrawings>();
        if (defaults.RunningContentContext != null || GetNativeCellTextRotation(cell.TextDirection) != 0 ||
            !cell.Node().HasDescendant(WordXml.Wp, "anchor")) return result;
        foreach (WordParagraph paragraph in EnumerateNativeTableCellElements(cell).OfType<WordParagraph>()) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            OfficeXmlNode node = paragraph.Node();
            if (node.IsNone || !node.HasDescendant(WordXml.Wp, "anchor") || paragraph._document.EquationOccurrences(node).Count > 0 ||
                paragraph.GetBodySection() is not { } section) continue;
            var style = new PdfCore.PdfParagraphStyle();
            var drawings = new HashSet<OfficeXmlNode>();
            int imageCount = 0;
            foreach (WordParagraph run in GetNativeRuns(paragraph, includeInlineContentControls: true)) {
                if (IsNativeHiddenTextRun(run, paragraph)) continue;
                foreach (OfficeXmlNode child in run.EffectiveRunContentNodes())
                    if (child.IsW("drawing") && IsNativeCellFloatingDrawing(child) &&
                        (placesTextBoxes || !child.HasDescendant(WordXml.W, "txbxContent")) &&
                        TryAddNativeCellDrawing(pdf, cell, paragraph, CreateNativeRunContentView(run, new[] { child }), child, section,
                            style, getMarker, notes, options, defaults, fontMap, ref imageCount)) drawings.Add(child);
            }
            if (style.AnchoredCanvas is { } canvas) result[node] = new NativeCellDrawings(canvas, drawings, imageCount);
        }
        return result;
    }

    /// <summary>True for a drawing laid out in its cell at a distance from the cell's content edge and its paragraph.</summary>
    private static bool IsNativeCellFloatingDrawing(OfficeXmlNode drawing) {
        OfficeXmlNode anchor = drawing.Child(WordXml.Wp, "anchor");
        return anchor.Exists && WordXml.ParseBoolean(anchor.Attr("layoutInCell")) != false &&
            WordConverterNodes.TryReadDrawingLayout(drawing, out WordDrawingLayoutInfo layout) &&
            !layout.UsesSimplePosition &&
            layout.HorizontalRelativeFrom == "column" && layout.VerticalRelativeFrom is "paragraph" or "line" &&
            layout.HorizontalOffsetPoints.HasValue && layout.VerticalOffsetPoints.HasValue;
    }

    /// <summary>True when every one of these boxes of a body table's cell is placed at its anchor.</summary>
    private static bool FloatsNativeCellTextBoxes(WordParagraph paragraph, IReadOnlyList<WordTextBox> boxes, WordPdfExportOptions? options) {
        return paragraph._document.EquationOccurrences(paragraph.Node()).Count == 0 &&
            paragraph.GetBodySection() is { } section && boxes.All(box => FloatsInNativeCell(box.DrawingNode()) &&
                TryGetNativePlacedTextBoxFrame(box, section, options, GetNativePageSize(section, options), out _));
    }

    /// <summary>True for a floating drawing in a cell of a body table that neither holds tables nor is held by one.</summary>
    private static bool FloatsInNativeCell(OfficeXmlNode drawing) {
        OfficeXmlNode cell = drawing.Ancestor(WordXml.W, "tc");
        OfficeXmlNode table = cell.IsNone ? cell : cell.Ancestor(WordXml.W, "tbl");
        return table.Exists && !WordRunFormatting.HoldsTable(table) && table.Ancestor(WordXml.W, "tbl").IsNone &&
            table.Ancestor(WordXml.W, "body").Exists && cell.WChild("tcPr").WChild("textDirection").IsNone && IsNativeCellFloatingDrawing(drawing);
    }

    private static bool TryAddNativeCellDrawing(INativePdfFlow pdf, WordTableCell cell, WordParagraph paragraph, WordParagraph view,
        OfficeXmlNode drawing, WordSection section, PdfCore.PdfParagraphStyle style, Func<WordParagraph, (int Level, string Marker)?>? getMarker,
        NativeNoteNumbering? notes, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int imageCount) {
        PdfCore.PdfCanvasBlock? before = style.AnchoredCanvas;
        if (IsNativeShapeGroupDrawing(drawing)) {
            ProjectNativeParagraphShapeGroups(pdf.PageSize, paragraph, new[] { view }, options, style, null, ref imageCount,
                layOutText: CreateNativeGroupTextLayout(pdf, section, getMarker, notes, options, defaults, fontMap));
            return style.AnchoredCanvas != before;
        }
        List<WordTextBox> boxes = view.GetTextBoxes().ToList();
        if (boxes.Count > 0) {
            var placed = new List<(WordTextBox, NativePlacedTextBoxFrame)>();
            foreach (WordTextBox box in boxes) {
                if (getMarker == null || notes == null || !TryGetNativePlacedTextBoxFrame(box, section, options, pdf.PageSize, out NativePlacedTextBoxFrame? frame)) return false;
                placed.Add((box, frame!));
            }
            var canvas = new PdfCore.PdfPageCanvas();
            if (before != null) canvas.AddItems(before.Items);
            AddNativePlacedTextBoxes(pdf, section, placed, canvas, getMarker!, notes!, options, defaults, fontMap);
            style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(canvas.Items);
            return true;
        }
        if (view.Image is { } picture && view.Chart == null)
            // The cell aligns a picture of its first paragraph together with the text.
            return ResolveNativeTableCellImageAnchor(cell, drawing, picture.Rotation ?? 0D) == null &&
                TryPrepareNativeBodyImage(picture, options, "table cell image", out byte[] bytes) &&
                TryAddNativeAnchoredImage(pdf, picture, bytes, picture.Width?.ToPoints() ?? 144D, picture.Height?.ToPoints() ?? 144D,
                    style, null, paragraph, options, "table cell image");
        return view.Shape is { } shape && view.Chart == null && TryAddNativeAnchoredShape(pdf, shape, style, section, options, ref imageCount);
    }

    /// <summary>The runs without the drawings that float beside them.</summary>
    private static List<WordParagraph> WithoutNativeCellDrawings(List<WordParagraph> runs, NativeCellDrawings drawings) {
        var own = new List<WordParagraph>();
        foreach (WordParagraph run in runs) {
            List<OfficeXmlNode> children = run.EffectiveRunContentNodes().ToList();
            if (!children.Any(drawings.Drawings.Contains)) {
                own.Add(run);
                continue;
            }
            List<OfficeXmlNode> rest = children.Where(child => !child.IsW("rPr") && !drawings.Drawings.Contains(child)).ToList();
            if (rest.Count > 0) own.Add(CreateNativeRunContentView(run, rest));
        }
        return own;
    }
}
