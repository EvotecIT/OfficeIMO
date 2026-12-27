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
        NativeDocumentDefaults defaults, NativeFontMap fontMap) {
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
                    if (child.IsW("drawing") && IsNativeCellFloatingDrawing(paragraph._document, child) &&
                        TryAddNativeCellDrawing(pdf, cell, paragraph, CreateNativeRunContentView(run, new[] { child }), child, section,
                            style, getMarker, notes, options, defaults, fontMap, ref imageCount)) drawings.Add(child);
            }
            if (style.AnchoredCanvas is { } canvas) result[node] = new NativeCellDrawings(canvas, drawings, imageCount);
        }
        return result;
    }

    /// <summary>True for a drawing laid out in its cell at a distance from the cell's content edge and its paragraph.</summary>
    private static bool IsNativeCellFloatingDrawing(WordDocument document, OfficeXmlNode drawing) {
        return drawing.Child(WordXml.Wp, "anchor").Exists && TryReadNativeDrawingLayout(document, drawing, out WordDrawingLayoutInfo layout) &&
            layout.LayoutInCell && !layout.UsesSimplePosition &&
            layout.HorizontalRelativeFrom == "column" && layout.VerticalRelativeFrom is "paragraph" or "line" &&
            layout.HorizontalOffsetPoints.HasValue && layout.VerticalOffsetPoints.HasValue;
    }

    /// <summary>
    /// Reads where a drawing is placed. In a table cell Word measures from the cell what is stored from the page or its margins:
    /// across from the edge of the cell for the page and from the edge of its content for the margins, and down from the top of
    /// its content. Since Word 2013 layout that includes drawings that are not laid out in their cell.
    /// </summary>
    private static bool TryReadNativeDrawingLayout(WordDocument document, OfficeXmlNode drawing, out WordDrawingLayoutInfo layout) {
        if (!WordConverterNodes.TryReadDrawingLayout(drawing, out layout)) return false;
        OfficeXmlNode paragraph = drawing.Ancestor(WordXml.W, "p");
        // A content control or custom XML around the paragraph changes nothing.
        OfficeXmlNode cell = paragraph.IsNone ? paragraph : GetNativeBlockContainer(paragraph);
        if (!cell.IsW("tc") || layout.Placement != WordDrawingPlacementKind.Anchored || layout.UsesSimplePosition ||
            !layout.LayoutInCell && !UsesModernNativeWordLayout(document) ||
            layout.HorizontalRelativeFrom is not ("column" or "page" or "margin") || layout.VerticalRelativeFrom is not ("paragraph" or "line" or "page" or "margin") ||
            layout.HorizontalOffset is not { } x || !layout.VerticalOffset.HasValue) return true;
        bool fromCell = layout.VerticalRelativeFrom is "page" or "margin";
        // The top of the content is the top of the first paragraph; the height of what is above a later one is not known here.
        OfficeXmlNode first = cell;
        do first = first.Elements().FirstOrDefault(element => element.IsW("p") || element.IsW("tbl") || IsNativeBlockWrapper(element));
        while (IsNativeBlockWrapper(first));
        if (fromCell && first != paragraph) return true;
        if (layout.HorizontalRelativeFrom == "page") x = OfficeLength.Points(x.ToPoints() - GetNativeCellLeftMargin(document, cell));
        layout = layout.PlacedInCell(x, fromCell ? "paragraph" : layout.VerticalRelativeFrom);
        return true;
    }

    private static double GetNativeCellLeftMargin(WordDocument document, OfficeXmlNode cell) {
        OfficeXmlNode table = cell.Ancestor(WordXml.W, "tbl"), properties = table.WChild("tblPr");
        IReadOnlyList<OfficeXmlNode> styles = GetNativeTableStyleChain(document, properties.WChild("tblStyle").WAttr("val"));
        return ReadNativeTableCellMarginDefault(cell.WChild("tcPr").WChild("tcMar")).Left ??
            GetNativeConditionalCellLeftMargin(document, table, cell, styles) ??
            ReadNativeTableCellMarginDefault(properties.WChild("tblCellMar")).Left ??
            styles.Select(style => ReadNativeTableCellMarginDefault(style.WChild("tblPr").WChild("tblCellMar")).Left).LastOrDefault(value => value.HasValue) ??
            (GetNativeStyleLookupCache(document)?.DefinesNormalTable == false ? NativeUndefinedTableCellMargin : 5.4D);
    }

    /// <summary>The left margin the table style gives the cell's row, column or band.</summary>
    private static double? GetNativeConditionalCellLeftMargin(WordDocument document, OfficeXmlNode table, OfficeXmlNode cell, IReadOnlyList<OfficeXmlNode> styles) {
        if (!styles.Any(style => style.WElements("tblStylePr").Any(part => part.WChild("tcPr").WChild("tcMar").WChild("left").Exists))) return null;
        NativeStyleLookupCache cache = GetNativeStyleLookupCache(document)!;
        NativeTableRowGroup? group = ActiveNativeTableRowGroup.Value;
        if (cache.ConditionalCellMargins is not { } margins || margins.Table != table || margins.Group != group)
            cache.ConditionalCellMargins = margins = new NativeConditionalCellMargins(table, group, ReadNativeConditionalCellLeftMargins(document, table));
        return margins.Left.TryGetValue(cell, out double left) ? left : null;
    }

    /// <summary>The left margins a table style gives the cells of the table read last, so its drawings do not lay it out again each.</summary>
    private sealed record NativeConditionalCellMargins(OfficeXmlNode Table, NativeTableRowGroup? Group, Dictionary<OfficeXmlNode, double> Left);

    private static Dictionary<OfficeXmlNode, double> ReadNativeConditionalCellLeftMargins(WordDocument document, OfficeXmlNode table) {
        var left = new Dictionary<OfficeXmlNode, double>();
        WordTable view = document.ReadOnlyTableView(table);
        TableLayout layout = TableLayoutCache.GetLayout(view);
        var margins = new PdfCore.PdfTableStyle {
            HeaderRowCount = GetNativeTableVisualHeaderRowCount(view, layout.Rows.Count, GetNativeTableRepeatedHeaderRowCount(view, layout.Rows.Count))
        };
        ApplyNativeTableConditionalPaddings(view, layout, GetNativeTableStyleDefaults(view, GetNativeDocumentDefaults(document), ignoreFallbackTableStyle: false), margins);
        for (int row = 0; row < layout.Rows.Count; row++) {
            int column = GetNativeTableRowStartColumn(layout, row);
            foreach (WordTableCell candidate in layout.Rows[row]) {
                if (margins.CellPaddings?.TryGetValue((row, column), out PdfCore.PdfCellPadding? padding) == true && padding.Left is { } value)
                    left[candidate.Node()] = value.ToPoints();
                if (!IsNativeHorizontalMergeContinuation(candidate)) column += GetNativeCellColumnSpan(candidate);
            }
        }
        return left;
    }

    /// <summary>True when every one of these boxes of a body table's cell is placed at its anchor.</summary>
    private static bool FloatsNativeCellTextBoxes(WordParagraph paragraph, IReadOnlyList<WordTextBox> boxes, WordPdfExportOptions? options) {
        return paragraph._document.EquationOccurrences(paragraph.Node()).Count == 0 &&
            paragraph.GetBodySection() is { } section && boxes.All(box => FloatsInNativeCell(paragraph._document, box.DrawingNode()) &&
                TryGetNativePlacedTextBoxFrame(box, section, options, GetNativePageSize(section, options), out _));
    }

    /// <summary>True for a floating drawing in a cell without tables, in a body table that no other table holds.</summary>
    private static bool FloatsInNativeCell(WordDocument document, OfficeXmlNode drawing) {
        OfficeXmlNode cell = drawing.Ancestor(WordXml.W, "tc");
        OfficeXmlNode table = cell.IsNone ? cell : cell.Ancestor(WordXml.W, "tbl");
        return table.Exists && !WordRunFormatting.HoldsTable(cell) && table.Ancestor(WordXml.W, "tbl").IsNone &&
            table.Ancestor(WordXml.W, "body").Exists && cell.WChild("tcPr").WChild("textDirection").IsNone && IsNativeCellFloatingDrawing(document, drawing);
    }

    private static bool TryAddNativeCellDrawing(INativePdfFlow pdf, WordTableCell cell, WordParagraph paragraph, WordParagraph view,
        OfficeXmlNode drawing, WordSection section, PdfCore.PdfParagraphStyle style, Func<WordParagraph, (int Level, string Marker)?>? getMarker,
        NativeNoteNumbering? notes, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int imageCount) {
        PdfCore.PdfCanvasBlock? before = style.AnchoredCanvas;
        if (IsNativeShapeGroupDrawing(drawing)) {
            ProjectNativeParagraphShapeGroups(pdf.PageSize, paragraph, new[] { view }, options, style, null, ref imageCount, anchorSection: section,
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
