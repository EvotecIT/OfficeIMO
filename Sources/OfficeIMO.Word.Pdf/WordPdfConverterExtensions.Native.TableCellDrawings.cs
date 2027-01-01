using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>The drawings a cell paragraph floats, how many pictures they hold, and the text boxes that stand in its lines.</summary>
    private sealed record NativeCellDrawings(PdfCore.PdfCanvasBlock? Canvas, HashSet<OfficeXmlNode> Drawings, int GroupImages,
        Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> InlineBoxes);

    /// <summary>
    /// Prepares the text boxes, shapes, groups and pictures that float in a cell. Word places them from the
    /// cell and their paragraph. The row makes room only for those the text wraps around.
    /// </summary>
    private static Dictionary<OfficeXmlNode, NativeCellDrawings> CreateNativeCellDrawings(INativePdfFlow pdf, WordTableCell cell,
        Func<WordParagraph, (int Level, string Marker)?>? getMarker, NativeNoteNumbering? notes, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fontMap) {
        var result = new Dictionary<OfficeXmlNode, NativeCellDrawings>();
        if (GetNativeCellTextRotation(cell) != 0 || !HasDrawing(cell.Node())) return result;
        foreach (WordParagraph paragraph in EnumerateNativeTableCellElements(cell).OfType<WordParagraph>()) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            OfficeXmlNode node = paragraph.Node();
            if (node.IsNone || !HasDrawing(node) || paragraph._document.EquationOccurrences(node).Count > 0 ||
                (paragraph.GetBodySection() ?? defaults.RunningContentSection) is not { } section) continue;
            var style = new PdfCore.PdfParagraphStyle();
            var drawings = new HashSet<OfficeXmlNode>();
            int imageCount = 0;
            List<WordParagraph> runs = GetNativeRuns(paragraph, includeInlineContentControls: true);
            Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> inlineBoxes = CreateNativeInlineTextBoxes(pdf, paragraph, runs, section, getMarker, notes,
                options, defaults, fontMap, ref imageCount);
            drawings.UnionWith(inlineBoxes.Keys);
            foreach (WordParagraph run in runs) {
                if (IsNativeHiddenTextRun(run, paragraph)) continue;
                foreach (OfficeXmlNode child in run.EffectiveRunContentNodes())
                    if (IsNativeCellFloatingDrawing(paragraph._document, child, out PdfCore.PdfCellAnchor? anchor) &&
                        TryAddNativeCellDrawing(anchor!, pdf, cell, paragraph, CreateNativeRunContentView(run, new[] { child }), child, section,
                            style, getMarker, notes, options, defaults, fontMap, ref imageCount)) drawings.Add(child);
            }
            if (drawings.Count > 0) result[node] = new NativeCellDrawings(style.AnchoredCanvas, drawings, imageCount, inlineBoxes);
        }
        return result;

        static bool HasDrawing(OfficeXmlNode node) => node.HasDescendant(WordXml.Wp, "anchor") || node.HasDescendant(WordXml.V, "imagedata") ||
            node.HasDescendant(WordXml.W, "txbxContent");
    }

    /// <summary>Reports the shape groups of a cell paragraph that neither stand in its lines nor float in the cell.</summary>
    private static void ReportNativeUndrawnCellGroups(WordParagraph paragraph, IReadOnlyDictionary<OfficeXmlNode, NativeCellDrawings>? drawings,
        IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun> inlineObjects, WordPdfExportOptions? options) {
        OfficeXmlNode node = paragraph.Node();
        if (options == null || !node.HasDescendant(WordXml.W, "drawing") && !node.HasDescendant(WordXml.V, "group")) return;
        bool places = drawings != null && paragraph._document.EquationOccurrences(node).Count == 0;
        foreach (NativeShapeGroupSource source in EnumerateNativeVisibleShapeGroups(paragraph, GetNativeRuns(paragraph, includeInlineContentControls: true)))
            // Placing a group in the cell reports what it cannot draw.
            if (source.Legacy.Exists || IsNativeShapeGroupDrawing(source.Drawing) && !inlineObjects.ContainsKey(source.Drawing) &&
                !(places && FloatsInNativeCell(paragraph._document, source.Drawing)))
                AddNativeExportWarning(options, "native-shape-group-unsupported", "table cell shape group",
                    "A shape group in a table cell was left out. Groups in the older VML markup, floating groups in cells with turned text and groups with unsupported geometry are not drawn there.");
    }

    /// <summary>
    /// True for a floating drawing, or the element of a floating legacy picture, that is placed from its cell, or in older
    /// layout from the page although a cell anchors it.
    /// </summary>
    private static bool IsNativeCellFloatingDrawing(WordDocument document, OfficeXmlNode drawing, out PdfCore.PdfCellAnchor? anchor) {
        anchor = null;
        if (drawing.IsW("pict") || drawing.IsW("object")) {
            OfficeXmlNode shape = drawing.Child(WordXml.V, "shape");
            return IsNativeFloatingVmlPicture(shape) && TryReadNativeDrawingLayout(document, shape, out _, out anchor) && anchor != null;
        }
        return drawing.IsW("drawing") && drawing.Child(WordXml.Wp, "anchor") is { Exists: true } frame && !IsNativeInlineAnchor(frame) && TryReadNativeDrawingLayout(document, drawing, out _, out anchor) && anchor != null;
    }

    /// <summary>Reads where a drawing is placed; for one in a table cell its offsets from the frame its anchor names.</summary>
    private static bool TryReadNativeDrawingLayout(WordDocument document, OfficeXmlNode drawing, out WordDrawingLayoutInfo layout) =>
        TryReadNativeDrawingLayout(document, drawing, out layout, out _);

    /// <summary>
    /// Reads where a drawing is placed. In a table cell Word takes the cell for the page: across, the page is the inside of the
    /// cell's borders, the margins are the edges of its content and the margin strips the cell's own margins. Down, everything
    /// that is not measured from the paragraph or line is measured from the top of the cell's content, and an alignment puts
    /// the drawing there. Before Word 2013 layout a drawing can opt out of its cell, unless it is measured from its line.
    /// </summary>
    private static bool TryReadNativeDrawingLayout(WordDocument document, OfficeXmlNode drawing, out WordDrawingLayoutInfo layout, out PdfCore.PdfCellAnchor? anchor) {
        anchor = null;
        if (!(drawing.Is(WordXml.V, "shape") || IsNativeVmlBasicShape(drawing) ? TryReadNativeFloatingPictureLayout(drawing, out layout) : WordConverterNodes.TryReadDrawingLayout(drawing, out layout)))
            return false;
        OfficeXmlNode paragraph = GetNativeDrawingOwner(drawing, "p");
        // A content control or custom XML around the paragraph changes nothing.
        OfficeXmlNode cell = paragraph.IsNone ? paragraph : GetNativeBlockContainer(paragraph);
        if (!cell.IsW("tc") || layout.Placement != WordDrawingPlacementKind.Anchored || layout.UsesSimplePosition) return true;
        if (!layout.LayoutInCell && layout.VerticalRelativeFrom != "line" && !UsesModernNativeWordLayout(document)) {
            anchor = new PdfCore.PdfCellAnchor { OutsideCell = true };
            return true;
        }
        bool fromTop = layout.VerticalRelativeFrom is not ("paragraph" or "line");
        OfficeXmlNode effects = drawing.Child(WordXml.Wp, "anchor").Child(WordXml.Wp, "effectExtent");
        double Extent(string side) => Math.Max(0L, effects.Int64Attr(side) ?? 0L) / NativeEmusPerPoint;
        anchor = new PdfCore.PdfCellAnchor {
            Frame = layout.HorizontalRelativeFrom switch {
                "page" => PdfCore.PdfCellAnchorFrame.Cell,
                "leftMargin" or "insideMargin" or "outsideMargin" => PdfCore.PdfCellAnchorFrame.LeftMargin,
                "rightMargin" => PdfCore.PdfCellAnchorFrame.RightMargin,
                _ => PdfCore.PdfCellAnchorFrame.Content
            },
            Alignment = layout.HorizontalOffset.HasValue ? null : layout.HorizontalAlignment switch { "center" => .5D, "right" or "outside" => 1D, _ => 0D },
            FromContentTop = fromTop,
            Width = layout.WidthPoints, ExtentLeft = Extent("l"), ExtentTop = Extent("t"), ExtentRight = Extent("r")
        };
        layout = layout.PlacedInCell(layout.HorizontalOffset ?? OfficeLength.Zero, fromTop ? "paragraph" : layout.VerticalRelativeFrom,
            layout.VerticalOffset ?? OfficeLength.Points(Extent("t")));
        return true;
    }

    /// <summary>The paragraph or cell a drawing stands in. A drawing in a tracked change is a copy with its markup and is looked up by its source.</summary>
    private static OfficeXmlNode GetNativeDrawingOwner(OfficeXmlNode drawing, string name) {
        OfficeXmlNode owner = drawing.Ancestor(WordXml.W, name);
        if (owner.Exists || CurrentNativeReviewMarkup is not { } markup) return owner;
        OfficeXmlNode source = markup.GetRevisionSource(drawing.Ancestor(WordXml.W, "r"));
        return source.Exists ? source.Ancestor(WordXml.W, name) : default;
    }

    /// <summary>The drawing in the document: of one in a tracked change, whose run is a copy with its markup, the drawing in the source of that run.</summary>
    private static OfficeXmlNode GetNativeSourceDrawing(OfficeXmlNode drawing) {
        if (drawing.Ancestor(WordXml.W, "p").Exists || CurrentNativeReviewMarkup is not { } markup) return drawing;
        OfficeXmlNode copy = drawing.Ancestor(WordXml.W, "r"), source = markup.GetRevisionSource(copy);
        if (source.IsNone) return drawing;
        bool SameName(OfficeXmlNode node) => node.NamespaceId == drawing.NamespaceId && node.LocalName == drawing.LocalName;
        int index = copy.DescendantElements().Where(SameName).TakeWhile(node => node != drawing).Count();
        OfficeXmlNode original = source.DescendantElements().Where(SameName).Skip(index).FirstOrDefault();
        return original.Exists ? original : drawing;
    }

    /// <summary>True when every one of these boxes of a table cell is drawn at its anchor or in its line. A header or footer takes the section that shows it.</summary>
    private static bool PlacesNativeCellTextBoxes(WordParagraph paragraph, IReadOnlyList<WordTextBox> boxes, WordPdfExportOptions? options,
        WordSection? runningSection = null) {
        return paragraph._document.EquationOccurrences(paragraph.Node()).Count == 0 &&
            (runningSection ?? paragraph.GetBodySection()) is { } section && boxes.All(box => (FloatsInNativeCell(paragraph._document, box.DrawingNode()) || StandsInNativeCellLine(box)) &&
                TryGetNativeCellTextBoxFrame(box, section, options, GetNativePageSize(section, options), runningSection != null, out _));
    }

    /// <summary>The frame of a box in a cell. A header or footer places the boxes there that it also places outside tables.</summary>
    private static bool TryGetNativeCellTextBoxFrame(WordTextBox box, WordSection section, WordPdfExportOptions? options, OfficePageSize page,
        bool runningStory, out NativePlacedTextBoxFrame? frame) =>
        TryGetNativePlacedTextBoxFrame(box, section, options, page, out frame) &&
        (!runningStory || !IsNativeShapeGroupMember(box.ContentNode()) && CanPaintNativePlacedTextBox(box, frame!));

    /// <summary>True for a floating drawing in a cell of a table in the body, a header or a footer, also of one inside another table.</summary>
    private static bool FloatsInNativeCell(WordDocument document, OfficeXmlNode drawing) {
        OfficeXmlNode cell = GetNativeDrawingOwner(drawing, "tc");
        OfficeXmlNode table = cell.IsNone ? cell : cell.Ancestor(WordXml.W, "tbl");
        return table.Exists && table.Ancestors().Any(story => story.IsW("body") || story.IsW("hdr") || story.IsW("ftr")) &&
            cell.WChild("tcPr").WChild("textDirection").IsNone && IsNativeCellFloatingDrawing(document, drawing, out _);
    }

    /// <summary>Adds a drawing to the ones its paragraph floats, to be placed when the size of the cell is known.</summary>
    private static bool TryAddNativeCellDrawing(PdfCore.PdfCellAnchor anchor, INativePdfFlow pdf, WordTableCell cell, WordParagraph paragraph, WordParagraph view,
        OfficeXmlNode drawing, WordSection section, PdfCore.PdfParagraphStyle style, Func<WordParagraph, (int Level, string Marker)?>? getMarker,
        NativeNoteNumbering? notes, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int imageCount) {
        IReadOnlyList<PdfCore.PdfCanvasItem> before = style.AnchoredCanvas?.Items ?? Array.Empty<PdfCore.PdfCanvasItem>();
        if (!TryAddNativeCellDrawing(pdf, cell, paragraph, view, drawing, section, style, getMarker, notes, options, defaults, fontMap, ref imageCount)) return false;
        var items = new List<PdfCore.PdfCanvasItem>(before);
        foreach (PdfCore.PdfCanvasItem added in style.AnchoredCanvas!.Items.Skip(before.Count)) {
            PdfCore.PdfCanvasItem item = added;
            if (anchor.OutsideCell && item is PdfCore.PdfCanvasAnchoredImageItem { Exclusion: not null } wrapped) {
                RecordNativeImageWrapApproximation(options, drawing, "table cell drawing",
                    "The drawing was placed on the page, but the table that anchors it does not go around it.");
                item = new PdfCore.PdfCanvasAnchoredImageItem(wrapped.SourceIdentity, wrapped.Content, wrapped.Width, wrapped.Height,
                    wrapped.Position, exclusion: null) { FittedContent = wrapped.FittedContent };
            }
            items.Add(new PdfCore.PdfCanvasCellAnchorItem(item, anchor));
        }
        style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(items) { SpaceAbove = style.AnchoredCanvas.SpaceAbove };
        return true;
    }

    private static bool TryAddNativeCellDrawing(INativePdfFlow pdf, WordTableCell cell, WordParagraph paragraph, WordParagraph view,
        OfficeXmlNode drawing, WordSection section, PdfCore.PdfParagraphStyle style, Func<WordParagraph, (int Level, string Marker)?>? getMarker,
        NativeNoteNumbering? notes, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int imageCount) {
        PdfCore.PdfCanvasBlock? before = style.AnchoredCanvas;
        bool runningStory = defaults.RunningContentContext != null;
        if (IsNativeShapeGroupDrawing(drawing)) {
            ProjectNativeParagraphShapeGroups(pdf.PageSize, paragraph, new[] { view }, options, style, null, ref imageCount, anchorSection: section,
                layOutText: CreateNativeGroupTextLayout(pdf, section, getMarker, notes, options, defaults, fontMap));
            return style.AnchoredCanvas != before;
        }
        List<WordTextBox> boxes = view.NativeTextBoxes().ToList();
        if (boxes.Count > 0) {
            var placed = new List<(WordTextBox, NativePlacedTextBoxFrame)>();
            foreach (WordTextBox box in boxes) {
                if (getMarker == null || notes == null || !TryGetNativeCellTextBoxFrame(box, section, options, pdf.PageSize, runningStory, out NativePlacedTextBoxFrame? frame)) return false;
                placed.Add((box, frame!));
            }
            var canvas = new PdfCore.PdfPageCanvas();
            if (before != null) canvas.AddItems(before.Items);
            AddNativePlacedTextBoxes(pdf, section, placed, canvas, getMarker!, notes!, options, defaults, fontMap, ref imageCount);
            style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(canvas.Items);
            return true;
        }
        if (view.Image is { } picture && GetNativeChart(view) == null)
            // The cell aligns a picture of its first paragraph together with the text.
            return ResolveNativeTableCellImageAnchor(cell, drawing, picture.Rotation ?? 0D) == null &&
                TryPrepareNativeBodyImage(picture, options, "table cell image", out byte[] bytes) &&
                TryAddNativeAnchoredImage(pdf, picture, bytes, picture.Width?.ToPoints() ?? 144D, picture.Height?.ToPoints() ?? 144D,
                    style, null, paragraph, options, "table cell image", section, runningStory);
        return view.NativeShape() is { } shape && GetNativeChart(view) == null && TryAddNativeAnchoredShape(pdf, shape, style, section, options, ref imageCount);
    }

    /// <summary>The runs without the drawings that float beside them. A text box that stands in the line gets a run of its own.</summary>
    private static List<WordParagraph> WithoutNativeCellDrawings(List<WordParagraph> runs, NativeCellDrawings drawings) {
        var own = new List<WordParagraph>();
        foreach (WordParagraph run in runs) {
            List<OfficeXmlNode> children = run.EffectiveRunContentNodes().ToList();
            if (!children.Any(drawings.Drawings.Contains)) {
                own.Add(run);
                continue;
            }
            var rest = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in children) {
                if (drawings.InlineBoxes.ContainsKey(child)) {
                    if (rest.Count > 0) own.Add(CreateNativeRunContentView(run, rest));
                    rest = new List<OfficeXmlNode>();
                    own.Add(CreateNativeRunContentView(run, new[] { child }));
                } else if (!child.IsW("rPr") && !drawings.Drawings.Contains(child)) rest.Add(child);
            }
            if (rest.Count > 0) own.Add(CreateNativeRunContentView(run, rest));
        }
        return own;
    }
}
