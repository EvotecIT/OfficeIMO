using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>The page rectangle, insets and stacking of an anchored header or footer text box.</summary>
    private sealed record NativePlacedTextBoxFrame(double X, double Y, double Width, double Height,
        double LeftInset, double TopInset, double RightInset, double BottomInset,
        bool ParagraphRelative, double? MarginOrigin, bool BehindDocument, long ZOrder,
        PdfCore.PdfImageTextExclusion? Exclusion, double CornerRadius = 0D, double InlineHeight = 0D, double Rotation = 0D,
        bool FirstLineRelative = false, string? VerticalAlignment = null, bool FollowsLine = false,
        PdfCore.PdfVerticalMarginAnchor? VerticalMargins = null, PdfCore.PdfTextColumnAnchor? Column = null) {
        /// <summary>How far the outline of a legacy box turns while its text stays upright.</summary>
        internal double OutlineRotation { get; init; }
    }

    /// <summary>
    /// Lays out anchored header, footer and body text boxes as Word does: each box keeps its own position,
    /// size and insets, and its paragraphs use the ordinary paragraph route inside that rectangle. The anchor
    /// paragraph keeps its own text and line.
    /// </summary>
    private static bool TryRenderNativePlacedRunningTextBoxParagraph(INativePdfFlow pdf, WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, (int Level, string Marker)? marker, Func<WordParagraph, (int Level, string Marker)?> getMarker,
        NativeNoteNumbering notes, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap,
        WordParagraph? nextParagraph) {
        // Body paragraphs place their boxes the same way; table cells, notes and text boxes keep the bounded flow.
        WordSection? section = defaults.RunningContentContext != null ? defaults.RunningContentSection
            : IsNativePlainBodyParagraph(paragraph) && CanPlaceNativeBodyTextBoxes(paragraph._document, options)
                ? paragraph.GetBodySection() : null;
        var pictures = new List<WordImage>();
        var shapes = new List<WordShape>();
        var groups = new List<WordParagraph>();
        if (section == null ||
            !TryCollectNativePlacedRunningTextBoxes(pdf.PageSize, paragraph, runs, section, options,
                out List<(WordTextBox Box, NativePlacedTextBoxFrame Frame)> boxes, out List<WordParagraph> own, defaults, pictures, shapes, groups)) return false;
        // A box in an exact line stands out of it, which the ordinary route lays out unless the box is turned.
        if (defaults.RunningContentContext == null && boxes.Any(box => box.Frame.InlineHeight > 0D) &&
            boxes.All(box => !(box.Frame.InlineHeight > 0D) || StandsInNativeLine(box.Box)) && HasNativeExactLines(paragraph, defaults)) return false;
        var anchored = new PdfCore.PdfPageCanvas();
        // Pictures beside the boxes take the ordinary anchored picture route on the same canvas.
        foreach (WordImage picture in pictures) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            if (!TryPrepareNativeBodyImage(picture, options, "body image", out byte[] bytes)) continue;
            TryAddNativeAnchoredImage(pdf, picture, bytes, picture.Width?.ToPoints() ?? 144D, picture.Height?.ToPoints() ?? 144D,
                new PdfCore.PdfParagraphStyle(), anchored, paragraph, options, "body image", section,
                runningStory: defaults.RunningContentContext != null);
        }
        // The pictures that fill the boxes and the shapes beside them count together with these.
        int preparedPictures = pictures.Count;
        AddNativePlacedTextBoxes(pdf, section, boxes, anchored, getMarker, notes, options, defaults, fontMap, ref preparedPictures);

        if (paragraph.Node().WChild("pPr").WChild("framePr").Exists) {
            // The paragraph's empty line stands in its own frame, outside the story's flow.
            if (anchored.Items.Count > 0) {
                pdf.Paragraph(_ => { }, style: new PdfCore.PdfParagraphStyle {
                    AnchoredCanvas = new PdfCore.PdfCanvasBlock(anchored.Items),
                    SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero
                });
            }
            return true;
        }

        PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(paragraph, defaults, fontMap);
        // A list level without a visible marker still indents its text, as on the ordinary paragraph route.
        if (marker is { Marker.Length: 0 }) ApplyNativeMarkerlessListIndent(paragraph, style);
        bool hasMarker = marker is { Marker.Length: > 0 };
        if (hasMarker) {
            ApplyNativeInlineListIndent(paragraph, style);
            ApplyNativeInlineListMarkerAlignment(paragraph, marker!.Value.Marker, style, defaults, fontMap);
        }
        if (ShouldSuppressNativeContextualSpacingAfter(paragraph, nextParagraph)) style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
        if (ShouldSuppressNativeContextualSpacingBefore(paragraph)) style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
        // The document's first paragraph keeps its space before, as on the ordinary route.
        double startSpacing = 0D;
        if (defaults.RunningContentContext == null && RenderNativeDocumentStartSpacing(pdf, paragraph, style.SpacingBefore.GetValueOrDefault().ToPoints()))
            (startSpacing, style.SpacingBefore) = (style.SpacingBefore.GetValueOrDefault().ToPoints(), global::OfficeIMO.OfficeLength.Points(0D));
        if (anchored.Items.Count > 0) style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(anchored.Items);
        // Shapes beside the boxes, such as the arrows of a flow chart, join the same stacking order.
        foreach (WordShape shape in shapes)
            if (!TryAddNativeAnchoredShape(pdf, shape, style, section, options, ref preparedPictures) && options != null)
                AddNativeExportWarning(options, "native-mixed-drawable-unsupported", "body paragraph shape",
                    "A Word shape beside a text box could not be placed at its anchor and was left out.");
        ProjectNativeParagraphShapeGroups(pdf.PageSize, paragraph, groups, options, style, null, ref preparedPictures, runningStory: true, anchorSection: section,
            layOutText: CreateNativeGroupTextLayout(pdf, section, getMarker, notes, options, defaults, fontMap));
        KeepNativeAnchorsAboveLeadingSpace(style, startSpacing);
        KeepNativeAnchorsAbovePreservedSpacing(pdf, style);
        WordParagraph[] selected = own.ToArray();
        bool visible = selected.Any(run => IsNativeRenderableTextRun(run, paragraph));
        if (!visible && defaults.RunningContentContext != null) ClearNativeUnusableRunningIndents(style, section, options);
        List<int> references = GetNativeMixedTextBoxNoteNumbers(selected, notes, new HashSet<NativeNoteKey>());
        global::OfficeIMO.OfficeAlignment align = ResolveNativeParagraphAlign(paragraph, allowJustify: true);
        Action<PdfCore.PdfParagraph> build;
        if (visible || references.Count > 0 || hasMarker) {
            string text = string.Concat(selected.Select(run => run.Text));
            PdfCore.PdfParagraphStyle markerStyle = style;
            build = builder => AddNativeParagraphContent(builder, paragraph, marker, selected, visible, text,
                references, notes, options, defaults, fontMap,
                inlineMarkerColumnWidth: hasMarker ? ResolveNativeInlineListMarkerColumnWidth(paragraph, marker!.Value.Marker, markerStyle, defaults, fontMap) : null,
                projectedContentOnly: true);
        } else if (boxes[0].Frame.InlineHeight > 0D) {
            // An inline box stands on the baseline of its paragraph's line, which is as tall as the box.
            PdfCore.PdfTextRun mark = CreateNativeParagraphMarkStrut(paragraph, NativeTableStyleDefaults.Empty, defaults, fontMap);
            mark.ContributesLineBoxDescent = false;
            // A box taller than the room below the document's opening space stays there and runs past the bottom margin.
            global::OfficeIMO.OfficeInsets margins = GetNativeMargins(section!, options, (0D, 0D));
            double room = pdf.PageSize.Height.ToPoints() - margins.Top.ToPoints() - margins.Bottom.ToPoints() - startSpacing;
            double inlineHeight = startSpacing > 0D && room > 1D ? Math.Min(boxes[0].Frame.InlineHeight, room) : boxes[0].Frame.InlineHeight;
            OfficeXmlNode boxDrawing = boxes[0].Box.DrawingNode();
            NativeInlineObjectLine line = runs.Where(run => run.NativeTextBoxes().Any(box => box.DrawingNode() == boxDrawing))
                .Select(run => MeasureNativeInlineObjectLine(run, paragraph, defaults, fontMap)).FirstOrDefault();
            PdfCore.PdfTextRun boxLine = PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineBox(OfficeLength.Points(0.01D), OfficeLength.Points(inlineHeight),
                borderWidth: OfficeLength.Zero) { LeadingBelow = line.LeadingBelow });
            build = builder => builder.AddRuns(new[] { boxLine, mark });
        } else {
            // The anchor paragraph still owns an empty line in the font of its mark.
            build = builder => builder.AddRuns(new[] { CreateNativeParagraphMarkStrut(paragraph, NativeTableStyleDefaults.Empty, defaults, fontMap) });
        }
        // The anchor paragraph keeps its own shading, borders and bottom rule, as on the ordinary route.
        if (CreateNativeParagraphPanelStyle(paragraph, style) is { } panelStyle) {
            style = style.Clone();
            style.IndentStart -= panelStyle.LeftInset;
            style.IndentEnd -= panelStyle.RightInset;
            pdf.PanelParagraph(builder => {
                using NativePaintedPanelScope paintedPanel = EnterNativePaintedPanel(paragraph, panelStyle.Background);
                build(builder);
            }, panelStyle, align, null, style);
        } else if (!hasMarker && CreateNativeBottomBorderRuleStyle(paragraph, style) is { } ruleStyle) {
            style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
            pdf.Paragraph(build, align, style: style);
            RenderNativeBorderRule(pdf, ruleStyle, GetNativeEffectiveParagraphBorders(paragraph).Bottom);
        } else {
            pdf.Paragraph(build, align, style: style);
        }
        RecordNativeParagraphBarTabDiagnostics(paragraph, options, "anchored text-box paragraph");
        return true;
    }

    /// <summary>
    /// Prepares the text boxes of a body paragraph whose other content needs the ordinary paragraph route, such as
    /// inline pictures, equations or groups. The boxes float at their anchors; the paragraph lays out the rest.
    /// </summary>
    private static bool TryPrepareNativeBodyTextBoxCanvas(INativePdfFlow pdf, WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, Func<WordParagraph, (int Level, string Marker)?> getMarker,
        NativeNoteNumbering notes, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap,
        Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> inlineBoxes, ref int preparedPictures, out PdfCore.PdfCanvasBlock? canvas, out List<WordParagraph> own) {
        canvas = null;
        own = new List<WordParagraph>();
        if (defaults.RunningContentContext != null || !IsNativePlainBodyParagraph(paragraph) ||
            !CanPlaceNativeBodyTextBoxes(paragraph._document, options) || paragraph.GetBodySection() is not { } section ||
            !TryCollectNativeBodyTextBoxes(pdf.PageSize, paragraph, runs, section, options, inlineBoxes.Keys,
                out List<(WordTextBox Box, NativePlacedTextBoxFrame Frame)> boxes, out own)) return false;
        var anchored = new PdfCore.PdfPageCanvas();
        AddNativePlacedTextBoxes(pdf, section, boxes, anchored, getMarker, notes, options, defaults, fontMap, ref preparedPictures);
        if (anchored.Items.Count > 0) canvas = new PdfCore.PdfCanvasBlock(anchored.Items);
        return true;
    }

    /// <summary>Qualifies every anchored box of a body paragraph and keeps the rest of its runs.</summary>
    private static bool TryCollectNativeBodyTextBoxes(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, WordSection section, WordPdfExportOptions? options, ICollection<OfficeXmlNode> inlineBoxes,
        out List<(WordTextBox Box, NativePlacedTextBoxFrame Frame)> boxes, out List<WordParagraph> own) {
        boxes = new List<(WordTextBox, NativePlacedTextBoxFrame)>();
        own = new List<WordParagraph>();
        bool hasGroup = false;
        // Equations are placed among the paragraph's runs by the mixed route, which keeps them in source order.
        if (paragraph.Node().WChild("pPr").WChild("framePr").Exists || paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0) return false;
        foreach (WordParagraph run in runs) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            if (IsNativeHiddenTextRun(run, paragraph) || !run.NativeTextBoxes().Any()) {
                own.Add(run);
                continue;
            }
            var rest = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                if (child.IsW("rPr")) continue;
                if (inlineBoxes.Contains(child)) {
                    // A box that stands in the line gets a run of its own.
                    if (rest.Count > 0) own.Add(CreateNativeRunContentView(run, rest));
                    rest = new List<OfficeXmlNode>();
                    own.Add(CreateNativeRunContentView(run, new[] { child }));
                    continue;
                }
                // A shape group draws the text boxes it holds.
                if (child.IsW("drawing") && IsNativeShapeGroupDrawing(child)) {
                    rest.Add(child);
                    hasGroup = true;
                    continue;
                }
                List<WordTextBox> childBoxes = CreateNativeRunContentView(run, new[] { child }).NativeTextBoxes().ToList();
                if (childBoxes.Count == 0) {
                    rest.Add(child);
                    continue;
                }
                foreach (WordTextBox box in childBoxes) {
                    if (!TryGetNativePlacedTextBoxFrame(box, section, options, pageSize, out NativePlacedTextBoxFrame? frame) ||
                        frame!.InlineHeight > 0D) return false;
                    boxes.Add((box, frame));
                }
            }
            if (rest.Count > 0) own.Add(CreateNativeRunContentView(run, rest));
        }
        return boxes.Count > 0 || hasGroup || inlineBoxes.Count > 0;
    }

    /// <summary>
    /// The frame at another size. Word sizes a box to its text with the insets of the stored size, and then takes the corners
    /// and the insets that follow from its shape from the size it has.
    /// </summary>
    private static NativePlacedTextBoxFrame ResizeNativePlacedTextBox(WordTextBox box, NativePlacedTextBoxFrame frame, double width, double height) {
        OfficeXmlNode properties = box.ShapePropertiesNode();
        double left, top, right, bottom, corner;
        if (box.DrawingNode().IsNone) {
            OfficeXmlNode textBox = GetNativeVmlTextBoxNode(box);
            (left, top, right, bottom) = GetNativeVmlTextBoxInsets(textBox, width, height, out corner);
        } else {
            if (!TryGetNativeTextBoxInsets(properties, box.TextBodyPropertiesNode(), width, height, out left, out top, out right, out bottom)) return frame;
            corner = GetNativePlacedTextBoxCornerRadius(properties, width, height);
        }
        return frame with { Width = width, Height = height, CornerRadius = corner, LeftInset = left, TopInset = top, RightInset = right, BottomInset = bottom };
    }

    private static bool GrowsNativeTextBoxWithText(WordTextBox box) =>
        box.TextBodyPropertiesNode().Child(WordXml.A, "spAutoFit").Exists ||
        ParseNativeVmlStyle(GetNativeVmlTextBoxNode(box).Attr("style")).TryGetValue("mso-fit-shape-to-text", out string? fits) &&
            ParseNativeVmlBoolean(fits) == true;

    /// <summary>
    /// Lays out qualified boxes, back to front, on the canvas of the paragraph that anchors them. The pictures that fill them
    /// count against the limit of that paragraph.
    /// </summary>
    private static void AddNativePlacedTextBoxes(INativePdfFlow pdf, WordSection section,
        List<(WordTextBox Box, NativePlacedTextBoxFrame Frame)> boxes, PdfCore.PdfPageCanvas anchored,
        Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering notes, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fontMap, ref int preparedPictures) {
        foreach (var (box, frame) in boxes.OrderBy(entry => entry.Frame.ZOrder)) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            // The box paints in its own coordinates, from its top-left corner.
            var content = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            OfficeShape? decoration = CreateNativePlacedTextBoxDecoration(box, frame);
            double outline = GetNativePlacedTextBoxOutlineInset(decoration);
            Func<OfficeShape, OfficeDrawing>? pictureFill = PrepareNativeTextBoxPicture(box, frame, options, ref preparedPictures, out OfficeShape? pictureOutline);
            if (pictureFill != null) decoration = pictureOutline;
            double contentWidth = frame.Width - frame.LeftInset - frame.RightInset - 2D * outline;
            double contentHeight = frame.Height - frame.TopInset - frame.BottomInset - 2D * outline;
            // A box that resizes to fit its text keeps the side its position aligns, or its top, and takes its fill and outline along.
            bool growsWithText = GrowsNativeTextBoxWithText(box);
            // A stored height no taller than the insets still grows to its text.
            if (growsWithText) contentHeight = Math.Max(contentHeight, 1D);
            IReadOnlyList<PdfCore.IPdfBlock> blocks = contentHeight > 0D
                ? CaptureNativeTextBoxBlocks(pdf, section, box, contentWidth, getMarker, notes, options, defaults, fontMap) : Array.Empty<PdfCore.IPdfBlock>();
            if (blocks.Count > 0 && growsWithText) {
                // Without a fill or outline there is nothing to grow, so the clip only has to clear the page.
                double clipHeight = decoration == null ? Math.Max(frame.Height, pdf.PageSize.Height.ToPoints()) : frame.Height;
                content.PlacedFlow(blocks, frame.LeftInset + outline, frame.TopInset + outline, contentWidth, contentHeight,
                    0D, 0D, frame.Width, clipHeight, Fit, frame.BottomInset + outline,
                    unwrappedAnchor: GetNativeUnwrappedTextBoxAnchor(box), growingFrameTurn: frame.Rotation, storedFrameHeight: frame.Height,
                    heightAnchor: frame.VerticalAlignment switch { "center" => .5D, "bottom" => 1D, _ => 0D });

                PdfCore.PdfFittedFrame Fit(double width, double height) {
                    NativePlacedTextBoxFrame fitted = ResizeNativePlacedTextBox(box, frame, width, height);
                    OfficeShape? background = pictureFill == null ? CreateNativePlacedTextBoxDecoration(box, fitted)
                        : CreateNativeTextBoxShape(box, width, height, fitted.CornerRadius, out _);
                    return new PdfCore.PdfFittedFrame(background, background == null ? null : pictureFill?.Invoke(background),
                        fitted.LeftInset + outline, fitted.TopInset + outline, fitted.RightInset + outline);
                }
            } else {
                if (pictureFill != null)
                    content.Drawing(pictureFill(decoration!), OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(decoration!.Width), OfficeLength.Points(decoration.Height));
                else if (decoration != null && frame.OutlineRotation != 0D)
                    content.Effect(OfficeTransform.RotateDegrees(frame.OutlineRotation, decoration.Width / 2D, decoration.Height / 2D)
                            .Then(OfficeTransform.Translate((frame.Width - decoration.Width) / 2D, (frame.Height - decoration.Height) / 2D)), 1D,
                        nested => nested.Shape(decoration, OfficeLength.Zero, OfficeLength.Zero));
                else if (decoration != null)
                    content.Shape(decoration, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D));
                if (blocks.Count > 0)
                    content.PlacedFlow(blocks, frame.LeftInset + outline, frame.TopInset + outline, contentWidth, contentHeight,
                        0D, 0D, frame.Width, frame.Height, contentAlignment: GetNativeTextBoxContentAlignment(box));
            }
            IReadOnlyList<PdfCore.PdfCanvasItem> items = content.Items;
            if (frame.Rotation != 0D && items.Count > 0) {
                // The box and its text turn around the center of its unrotated frame.
                var turned = new PdfCore.PdfPageCanvas();
                turned.Effect(OfficeTransform.RotateDegrees(frame.Rotation, frame.Width / 2D, frame.Height / 2D), 1D, nested => nested.AddItems(content.Items));
                items = turned.Items;
            }
            // An unpainted box still keeps wrapped text out of its rectangle.
            if (items.Count == 0 && frame.Exclusion == null) continue;
            if (frame.Exclusion != null) {
                // A wrapping box shares the picture route, which places it once and keeps text out of it.
                // Like a running-story picture, it paints in the story's in-front layer, ordered by z-order
                // with every other drawing of the header or footer, whichever paragraph anchors it.
                PdfCore.PdfCanvasAnchoredImageItem item = CreateNativeTurnedAnchorItem(box.ContentNode(), items, frame.Width, frame.Height,
                    new PdfCore.PdfAnchoredImagePosition(frame.X, frame.Y, frame.MarginOrigin.HasValue, frame.MarginOrigin ?? 0D,
                        frame.ParagraphRelative, frame.FirstLineRelative, frame.FollowsLine, frame.VerticalMargins, frame.Column), frame.Exclusion, frame.Rotation, paint => new PdfCore.PdfCanvasInFrontOfTextItem(paint, frame.ZOrder));
                if (defaults.RunningContentContext == null && box.DrawingNode() is { Exists: true } wrappedDrawing)
                    item.AnchorCharacter = GetNativeAnchorLineCharacter(box.Document, wrappedDrawing);
                if (growsWithText) item.FittedContent = content.Items.OfType<PdfCore.PdfCanvasFlowItem>().FirstOrDefault();
                anchored.AddItems(new PdfCore.PdfCanvasItem[] { item });
                continue;
            }
            var placed = new PdfCore.PdfPageCanvas();
            placed.Effect(OfficeTransform.Translate(frame.X, frame.Y), 1D, nested => nested.AddItems(items));
            items = FollowNativeVerticalMargins(placed.Items, frame.VerticalMargins);
            if (frame.MarginOrigin is { } marginOrigin)
                items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasMarginAnchorItem(items, marginOrigin) { FollowsLine = frame.FollowsLine, Column = frame.Column } };
            if (frame.ParagraphRelative)
                items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasParagraphAnchorItem(items, frame.FirstLineRelative) };
            // Word stacks the box against all of the story's text: behind it, or in front of it.
            items = frame.BehindDocument
                ? new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasBehindTextItem(items, frame.ZOrder) }
                : new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasInFrontOfTextItem(items, frame.ZOrder) };
            if (defaults.RunningContentContext == null && box.DrawingNode() is { Exists: true } boxDrawing)
                SetNativeAnchorCharacter(items, GetNativeAnchorLineCharacter(box.Document, boxDrawing));
            anchored.AddItems(items);
        }
    }

    private static IReadOnlyList<PdfCore.IPdfBlock> CaptureNativeTextBoxBlocks(INativePdfFlow pdf, WordSection section, WordTextBox box, double contentWidth,
        Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering notes, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fontMap) {
        IReadOnlyList<WordParagraph> inner = GetNativeTextBoxParagraphs(box);
        if (inner.Count == 0 || !(contentWidth > 0D)) return Array.Empty<PdfCore.IPdfBlock>();
        IReadOnlyList<WordElement> elements = box.ContentNode().Elements().Any(node => node.IsW("tbl"))
            ? CollapseNativeParagraphElements(box.Elements).ToList() : inner;
        IReadOnlyList<PdfCore.IPdfBlock> blocks = pdf.CaptureBlocks(builder => RenderNativeTextBoxFrameContent(builder,
            pdf.PageSize, section, elements, getMarker, notes, options, defaults, fontMap, contentWidth));
        // Links never lead into a cell, whose row can repeat on every page.
        return box.DrawingNode().Ancestor(WordXml.W, "tc").Exists ? blocks.Where(block => block is not PdfCore.BookmarkBlock).ToArray() : blocks;
    }

    private sealed class NativeBodyTextBoxPlacementResult {
        internal WordPdfExportOptions? Options;
        internal bool Computed, Result;
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<WordDocument, NativeBodyTextBoxPlacementResult>
        NativeBodyTextBoxPlacement = new();

    /// <summary>
    /// Body text boxes float only when every one of them can: a box left in the flow takes room there and
    /// moves the paragraphs that anchor the others, so mixing both routes misplaces the floating boxes.
    /// </summary>
    private static bool CanPlaceNativeBodyTextBoxes(WordDocument document, WordPdfExportOptions? options) {
        NativeBodyTextBoxPlacementResult cached = NativeBodyTextBoxPlacement.GetValue(document, _ => new NativeBodyTextBoxPlacementResult());
        lock (cached) {
            if (cached.Computed && ReferenceEquals(cached.Options, options)) return cached.Result;
        }
        bool result = true;
        int boxCount = 0;
        bool disallowedOverlap = false;
        foreach (OfficeXmlNode source in document.BodyNode().ModelDescendants("p")) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            if (!source.HasDescendant(WordXml.W, "txbxContent") || source.Ancestor(WordXml.W, "txbxContent").Exists) continue;
            WordParagraph paragraph = document.ParagraphView(source);
            List<WordParagraph> runs = GetNativeRuns(paragraph, includeInlineContentControls: true);
            IReadOnlyList<WordTextBox> visible = GetNativeVisibleTextBoxes(paragraph, runs);
            if (visible.Count == 0 || PlacesNativeCellTextBoxes(paragraph, visible, options)) continue;
            // Boxes that must not overlap need Word's repositioning, as in headers and footers.
            boxCount += visible.Count;
            disallowedOverlap |= visible.Any(box => box.AnchorNode().Is(WordXml.Wp, "anchor") && WordXml.ParseBoolean(box.AnchorNode().Attr("allowOverlap")) != true);
            if (boxCount > 1 && disallowedOverlap) {
                result = false;
                break;
            }
            if (!IsNativePlainBodyParagraph(paragraph) || paragraph.GetBodySection() is not WordSection section ||
                !TryCollectNativeBodyTextBoxes(GetNativePageSize(section, options), paragraph, runs, section, options,
                    CollectNativeInlineTextBoxes(paragraph, runs, section, options, GetNativePageSize(section, options), runningStory: false).ConvertAll(box => box.Drawing), out _, out _) &&
                !TryCollectNativePlacedRunningTextBoxes(GetNativePageSize(section, options), paragraph, runs, section, options,
                    out _, out _)) {
                result = false;
                break;
            }
        }
        lock (cached) {
            cached.Options = options;
            cached.Result = result;
            cached.Computed = true;
        }
        return result;
    }

    private static bool IsNativePlainBodyParagraph(WordParagraph paragraph) =>
        !paragraph.Node().Ancestors().Any(parent => parent.IsW("tc") || parent.IsW("txbxContent") ||
            parent.IsW("footnote") || parent.IsW("endnote") || parent.IsW("hdr") || parent.IsW("ftr"));

    /// <summary>
    /// Lays out the box's paragraphs exactly as the story lays out its own: the same paragraph route,
    /// spacing and contextual-spacing rules, markers, shading and borders, at the box's content width.
    /// </summary>
    private static void RenderNativeTextBoxFrameContent(PdfCore.PdfContentBuilder builder, global::OfficeIMO.OfficePageSize pageSize,
        WordSection section, IReadOnlyList<WordElement> elements, Func<WordParagraph, (int Level, string Marker)?> getMarker,
        NativeNoteNumbering notes, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap,
        double contentWidth) {
        var flow = new NativeSpacingCollapseFlow(new NativePdfColumnFlow(builder, pageSize), defaults, preserveInitialSpacingBefore: true);
        var destinations = new Dictionary<OfficeXmlNode, string>();
        for (int index = 0; index < elements.Count; index++) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            RenderNativeElement(flow, elements[index], section, getMarker, Array.Empty<int>(), notes, options,
                NativeTableOfContentsEntry.None, destinations, contentWidth, defaults, fontMap,
                index + 1 < elements.Count ? elements[index + 1] : null);
        }
    }

    /// <summary>
    /// Qualifies every visible box of the paragraph and selects the paragraph's own content. With the
    /// document defaults it also checks the paint the frame reproduces and the body text it must clear.
    /// </summary>
    private static bool TryCollectNativePlacedRunningTextBoxes(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, WordSection section, WordPdfExportOptions? options,
        out List<(WordTextBox Box, NativePlacedTextBoxFrame Frame)> boxes, out List<WordParagraph> own,
        NativeDocumentDefaults? defaults = null, List<WordImage>? pictures = null, List<WordShape>? shapes = null,
        List<WordParagraph>? groups = null) {
        boxes = new List<(WordTextBox, NativePlacedTextBoxFrame)>();
        own = new List<WordParagraph>();
        OfficeXmlNode source = paragraph.Node();
        if (paragraph._document.EquationOccurrences(source).Count > 0) return false;
        bool running = source.Parent.IsW("hdr") || source.Parent.IsW("ftr");
        // A framed anchor paragraph is positioned by its own frame. Its boxes are placed only when nothing else
        // in a header or footer paragraph needs that frame.
        bool framed = source.WChild("pPr").WChild("framePr").Exists;
        if (framed && !running) return false;
        // Boxes that must not overlap would need Word's repositioning; keep the bounded flow.
        if (defaults?.RunningStoryHasDisallowedTextBoxPeers == true) return false;
        int pictureLimit = options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph;
        int pictureCount = 0;
        int groupCount = 0;
        foreach (WordParagraph run in runs) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                options?.CancellationToken.ThrowIfCancellationRequested();
                if (child.IsW("rPr")) continue;
                WordParagraph view = CreateNativeRunContentView(run, new[] { child });
                // A header or footer draws a shape group with its boxes beside the separate ones, unless a field in
                // the group needs the text of the page.
                if (running && !framed && HasNativeParagraphShapeGroups(new[] { view }) &&
                    !child.Descendants(WordXml.W, "txbxContent").Any(HasNativeGroupTextField) &&
                    CanPlaceNativeRunningShapeGroups(pageSize, paragraph, section, options)) {
                    groups?.Add(view);
                    groupCount++;
                    continue;
                }
                List<WordTextBox> childBoxes = view.NativeTextBoxes().ToList();
                if (childBoxes.Count > 0) {
                    if (view.NativeGroupTextBoxes().Any()) return false;
                    foreach (WordTextBox box in childBoxes) {
                        if (!TryGetNativePlacedTextBoxFrame(box, section, options, pageSize, out NativePlacedTextBoxFrame? frame) ||
                            running && !CanPaintNativePlacedTextBox(box, frame!))
                            return false;
                        boxes.Add((box, frame!));
                    }
                    continue;
                }
                // A body picture that does not wrap text and has fixed geometry floats beside the boxes, as does
                // any anchored picture a header or footer places.
                if (view.Image is { } picture && view.NativeShape() == null && GetNativeChart(view) == null && !view.NativeGroupTextBoxes().Any() &&
                    (running ? picture.DrawingNode().Child(WordXml.Wp, "anchor").Exists &&
                            IsNativeRunningPictureDrawing(picture.DrawingNode(), section, options, GetNativeMargins(section, options, (0D, 0D)))
                        : IsNativePlainBodyParagraph(paragraph) && CanPlaceNativeBodyPicture(picture, section, options, pageSize))) {
                    // Past the paragraph image limit the paragraph takes the bounded route, which rejects it.
                    if (++pictureCount > pictureLimit) return false;
                    pictures?.Add(picture);
                    continue;
                }
                // So does a body shape without text that leaves the text alone.
                if (view.NativeShape() is { } sibling && !view.IsImage && GetNativeChart(view) == null && !view.NativeGroupTextBoxes().Any() &&
                    (running || IsNativePlainBodyParagraph(paragraph)) && !HasNativeParagraphShapeGroups(new[] { view }) &&
                    TryPrepareNativeAnchoredShape(sibling, section, options, pageSize, out _, out _, out _, out _, out PdfCore.PdfImageTextExclusion? exclusion, out _, storedMargins: running) && exclusion == null) {
                    shapes?.Add(sibling);
                    continue;
                }
                // Other drawables keep their established routes.
                if (view.NativeGroupTextBoxes().Any() || view.IsImage || view.NativeShape() != null || GetNativeChart(view) != null ||
                    HasNativeParagraphShapeGroups(new[] { view }) || HasNativeSmartArtGroup(paragraph, view, options)) return false;
                own.Add(view);
            }
        }
        // An inline box is placed only when it is alone on its line. In columns it stands in the line like one between words.
        if (boxes.Any(entry => entry.Frame.InlineHeight > 0D) &&
            (boxes.Count > 1 || HasNativeTextColumns(section) || pictureCount > 0 || groupCount > 0 || shapes?.Count > 0 || own.Any(run => IsNativeRenderableTextRun(run, paragraph)) ||
             WordDocumentTraversal.GetListInfo(paragraph)?.MarkerVisible == true)) return false;
        if (framed && (boxes.Any(entry => entry.Frame.ParagraphRelative) || pictureCount > 0 || shapes?.Count > 0 ||
            own.Any(run => !string.IsNullOrWhiteSpace(run.Text)))) return false;
        return boxes.Count > 0;
    }

    /// <summary>Admits an anchored body picture without wrapping whose position resolves without pagination.</summary>
    private static bool CanPlaceNativeBodyPicture(WordImage picture, WordSection section, WordPdfExportOptions? options,
        global::OfficeIMO.OfficePageSize pageSize) {
        OfficeXmlNode drawing = picture.DrawingNode();
        if (drawing.Child(WordXml.Wp, "anchor").IsNone ||
            !WordConverterNodes.TryReadDrawingLayout(drawing, out WordDrawingLayoutInfo layout) ||
            layout.WrapKind != WordDrawingWrapKind.None) return false;
        return TryResolveNativeAnchoredImagePlacement(picture.Document, drawing, layout, section, pageSize,
            GetNativeMargins(section, options), picture.Width?.ToPoints() ?? 144D, picture.Height?.ToPoints() ?? 144D, out _);
    }

    /// <summary>Resolves an anchored rectangular text box to its page rectangle without modifying source XML.</summary>
    private static bool TryGetNativePlacedTextBoxFrame(WordTextBox box, WordSection section, WordPdfExportOptions? options,
        global::OfficeIMO.OfficePageSize page, out NativePlacedTextBoxFrame? frame) {
        frame = null;
        OfficeXmlNode properties = box.ShapePropertiesNode();
        OfficeXmlNode drawing = box.DrawingNode();
        OfficeXmlNode content = box.ContentNode();
        // Nested boxes and tables in tables keep the bounded flow; a frame lays out ordinary paragraphs and tables.
        if (content.IsNone || content.HasDescendant(WordXml.W, "txbxContent") ||
            content.ModelDescendants("tbl").Any(table => table.Parent != content)) return false;
        if (drawing.IsNone) return TryGetNativeVmlTextBoxFrame(box, section, options, page, out frame);
        bool bodyBox = !drawing.Ancestors().Any(parent => parent.IsW("hdr") || parent.IsW("ftr"));
        // A body box of any shape floats with its own geometry; a header or footer places rectangles only.
        if (!bodyBox && (properties.Child(WordXml.A, "custGeom").Exists ||
            properties.Child(WordXml.A, "prstGeom") is { Exists: true } geometry &&
                (geometry.Attr("prst") is not ("rect" or "roundRect") || !HasNativePlainCornerAdjustment(geometry)) ||
            properties.Child(WordXml.A, "xfrm") is { Exists: true } transform &&
                (WordXml.ParseBoolean(transform.Attr("flipH")) == true ||
                 WordXml.ParseBoolean(transform.Attr("flipV")) == true)))
            return false;
        OfficeXmlNode inline = drawing.Child(WordXml.Wp, "inline");
        if (!TryReadNativeDrawingLayout(box.Document, drawing, out WordDrawingLayoutInfo layout) || layout.UsesSimplePosition ||
            layout.Placement != WordDrawingPlacementKind.Anchored && inline.IsNone) return false;
        OfficeXmlNode body = box.TextBodyPropertiesNode();
        double rotation = GetNativeDrawingRotation(properties);
        if (body.Exists && (body.Int32Attr("rot") is > 0 or < 0 ||
            // Text kept upright in a turned box is laid out in the turned box's own bounds.
            rotation != 0D && WordXml.ParseBoolean(body.Attr("upright")) == true ||
            body.Attr("vert") is { } vertical && vertical != "horz" ||
            body.Int32Attr("numCol") is > 1)) return false;

        // A line-relative body box is placed from the paragraph top, which is its line only when nothing
        // before the anchor can put it on a later line.
        if (bodyBox && layout.VerticalRelativeFrom == "line" && HasNativeLineContentBefore(box.Document, drawing)) return false;
        string? horizontalReference = layout.HorizontalRelativeFrom == "column" ? "margin" : layout.HorizontalRelativeFrom;
        string? verticalReference = layout.VerticalRelativeFrom == "line" ? "paragraph" : layout.VerticalRelativeFrom;
        global::OfficeIMO.OfficeInsets margins = GetNativeMargins(section, options, (0D, 0D));
        double width = layout.WidthPoints, height = layout.HeightPoints;
        OfficeXmlNode anchor = box.AnchorNode();
        OfficeXmlNode relativeWidth = anchor.IsNone ? default : anchor.Child(WordXml.Wp14, "sizeRelH");
        OfficeXmlNode relativeHeight = anchor.IsNone ? default : anchor.Child(WordXml.Wp14, "sizeRelV");
        // A box that resizes to fit its text ignores a height relative to the page or its margins.
        if (GrowsNativeTextBoxWithText(box)) relativeHeight = default;
        if (!TryGetNativeRunningRelativeExtent(ChildTextOrNull(relativeWidth, "pctWidth"), relativeWidth.Attr("relativeFrom"),
                page.Width.ToPoints(), margins.Left.ToPoints(), margins.Right.ToPoints(), ref width) ||
            !TryGetNativeRunningRelativeExtent(ChildTextOrNull(relativeHeight, "pctHeight"), relativeHeight.Attr("relativeFrom"),
                page.Height.ToPoints(), margins.Top.ToPoints(), margins.Bottom.ToPoints(), ref height) ||
            !(width > 0D) || !(height > 0D)) return false;
        double x, y, inlineHeight = 0D;
        PdfCore.PdfImageTextExclusion? exclusion = null;
        if (inline.Exists) {
            // The box starts where its line does: at the paragraph's indents, moved by its alignment.
            OfficeXmlNode extent = inline.Child(WordXml.Wp, "effectExtent");
            double Extent(string side) => Math.Max(0D, (extent.Int64Attr(side) ?? 0L) / 12700D);
            WordParagraph owner = box.Document.ParagraphView(drawing.Ancestor(WordXml.W, "p"));
            PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(owner);
            double lineLeft = margins.Left.ToPoints() + style.IndentStart.ToPoints() + style.FirstLineIndent.ToPoints();
            double slack = page.Width.ToPoints() - margins.Right.ToPoints() - style.IndentEnd.ToPoints() - lineLeft - width - Extent("l") - Extent("r");
            // An indent that leaves too little room moves the box no further than the margin.
            lineLeft = Math.Max(Math.Min(lineLeft, margins.Left.ToPoints()),
                Math.Min(lineLeft, page.Width.ToPoints() - margins.Right.ToPoints() - width - Extent("l") - Extent("r")));
            double share = ResolveNativeParagraphAlign(owner, allowJustify: false) switch {
                global::OfficeIMO.OfficeAlignment.Center => .5D, global::OfficeIMO.OfficeAlignment.Right => 1D, _ => 0D
            };
            x = lineLeft + Math.Max(0D, slack) * share + Extent("l");
            y = Extent("t");
            inlineHeight = y + height + Extent("b");
            horizontalReference = "margin";
            verticalReference = "paragraph";
        } else if (!TryGetNativeGroupAxis(horizontalReference, layout.HorizontalOffsetPoints, layout.HorizontalAlignment,
                page.Width.ToPoints(), margins.Left.ToPoints(), margins.Right.ToPoints(), width, false, out x, anchor) ||
            !TryGetNativeGroupAxis(verticalReference, layout.VerticalOffsetPoints, layout.VerticalAlignment,
                page.Height.ToPoints(), margins.Top.ToPoints(), margins.Bottom.ToPoints(), height, true, out y)) return false;

        if (inline.IsNone && (!anchor.Is(WordXml.Wp, "anchor") || !TryReadNativePlacedTextBoxExclusion(anchor, out exclusion)))
            return false;
        if (exclusion != null) exclusion = AddNativeEffectExtentToExclusion(anchor, exclusion);
        if (!TryGetNativeTextBoxInsets(properties, body, width, height, out double left, out double top, out double right, out double bottom)) return false;
        double corner = GetNativePlacedTextBoxCornerRadius(properties, width, height);
        var placed = new NativePlacedTextBoxFrame(x, y, width, height, left, top, right, bottom,
            ParagraphRelative: verticalReference == "paragraph",
            MarginOrigin: horizontalReference == "margin" ? margins.Left.ToPoints() : null,
            BehindDocument: IsNativeBehindText(layout), ZOrder: layout.RelativeHeight, Exclusion: exclusion, CornerRadius: corner,
            InlineHeight: inlineHeight, Rotation: rotation, FirstLineRelative: inline.Exists || layout.VerticalRelativeFrom == "line",
            VerticalAlignment: inline.Exists ? null : layout.VerticalAlignment,
            FollowsLine: bodyBox && inline.IsNone && FollowsNativeLine(box.Document, drawing, layout),
            VerticalMargins: inline.Exists ? null : CreateNativeVerticalMarginAnchor(verticalReference, layout.VerticalOffsetPoints.HasValue ? null : layout.VerticalAlignment, margins),
            Column: bodyBox && inline.IsNone ? CreateNativeTextColumnAnchor(drawing, layout, section, page, margins) : null);
        // Qualify the paragraphs at the width rendering gives them, inside the insets and the outline.
        double outline = GetNativePlacedTextBoxOutlineInset(CreateNativePlacedTextBoxDecoration(box, placed));
        if (!CanLayOutNativePlacedTextBoxContent(content, GetNativeTextBoxParagraphs(box), width - left - right - 2D * outline)) return false;
        frame = placed;
        return true;
    }

    /// <summary>
    /// A frame lays out ordinary paragraphs on one page at a fixed width. Page and column breaks, floating
    /// frames, floating drawings and indents that leave no text width keep the bounded flow instead.
    /// </summary>
    private static bool CanLayOutNativePlacedTextBoxContent(OfficeXmlNode content, IReadOnlyList<WordParagraph> paragraphs, double contentWidth) {
        if (content.DescendantElements(WordXml.W, "br").Any(IsNativeFlowBreak) ||
            content.HasDescendant(WordXml.W, "framePr") || content.HasDescendant(WordXml.W, "sectPr") ||
            content.DescendantElements(WordXml.Wp, "anchor").Any(anchor => !IsNativeInlineAnchor(anchor)) || content.DescendantElements(WordXml.V, "shape").Any(shape => !IsNativeInlineVmlPicture(shape)) ||
            content.HasDescendant(WordXml.V, "group")) return false;
        foreach (WordParagraph inner in paragraphs) {
            if (HasNativePageBreakBefore(inner)) return false;
            PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(inner);
            if (WordDocumentTraversal.GetListInfo(inner).HasValue) ApplyNativeInlineListIndent(inner, style);
            double textWidth = contentWidth - style.IndentStart.ToPoints() - style.IndentEnd.ToPoints();
            double firstLineWidth = textWidth - style.FirstLineIndent.ToPoints();
            if (!(textWidth > 0D) || !(firstLineWidth > 0D)) return false;
        }
        return true;
    }

    /// <summary>A text box is rectangular, so tight and through wrapping clear the same rectangle as square wrapping.</summary>
    private static bool TryReadNativePlacedTextBoxExclusion(OfficeXmlNode anchor, out PdfCore.PdfImageTextExclusion? exclusion) {
        exclusion = null;
        OfficeXmlNode wrapping = anchor.Child(WordXml.Wp, "wrapTight");
        if (wrapping.IsNone) wrapping = anchor.Child(WordXml.Wp, "wrapThrough");
        if (wrapping.IsNone)
            return TryReadNativeAnchoredImageExclusion(anchor, out exclusion, out _);
        PdfCore.PdfImageTextWrapSide side = wrapping.Attr("wrapText") switch {
            "left" => PdfCore.PdfImageTextWrapSide.Left,
            "right" => PdfCore.PdfImageTextWrapSide.Right,
            "largest" => PdfCore.PdfImageTextWrapSide.Largest,
            _ => PdfCore.PdfImageTextWrapSide.BothSides
        };
        exclusion = new PdfCore.PdfImageTextExclusion(PdfCore.PdfImageTextWrapKind.Square, side,
            Distance("distL"), Distance("distT"), Distance("distR"), Distance("distB"));
        return true;

        double Distance(string name) => TryReadNativeImageWrapDistance(anchor, name, out double points) ? points : 0D;
    }

    /// <summary>
    /// The frame paints solid fills and plain outlines. Like Word, the header and footer layer paints
    /// before the body, so a box that reaches into the body area stays under the body text even when
    /// it is in front of the header text.
    /// </summary>
    private static bool CanPaintNativePlacedTextBox(WordTextBox box, NativePlacedTextBoxFrame frame) {
        OfficeXmlNode properties = box.ShapePropertiesNode();
        if (properties.Exists && (properties.Child(WordXml.A, "gradFill").Exists ||
            properties.Child(WordXml.A, "blipFill") is { Exists: true } picture && picture.Child(WordXml.A, "stretch").IsNone ||
            properties.Child(WordXml.A, "pattFill").Exists || properties.Child(WordXml.A, "grpFill").Exists) ||
            HasNativeUnsupportedRunningTextBoxPaint(properties)) return false;
        if (CreateNativePlacedTextBoxDecoration(box, frame) is { StrokeOpacity: { } opacity } && opacity != 1D) return false;
        if (box.TextBodyPropertiesNode() is { Exists: true } body &&
            (body.Attr("anchor") is { } anchor && anchor is not ("t" or "ctr" or "b") ||
             body.Child(WordXml.A, "prstTxWarp") is { Exists: true } warp && warp.Attr("prst") != "textNoShape" ||
             body.Child(WordXml.A, "scene3d").Exists || body.Child(WordXml.A, "sp3d").Exists ||
             body.Child(WordXml.A, "normAutofit").Exists)) return false;
        return true;
    }

    /// <summary>Where a box's text sits vertically in its frame: at the top, centred or at the bottom.</summary>
    private static double GetNativeTextBoxContentAlignment(WordTextBox box) =>
        box.TextBodyPropertiesNode().Exists
            ? box.TextBodyPropertiesNode().Attr("anchor") switch { "ctr" => .5D, "b" => 1D, _ => 0D }
            : ParseNativeVmlStyle(GetNativeVmlTextBoxNode(box).Parent.Attr("style")).TryGetValue("v-text-anchor", out string? vmlAnchor)
                ? vmlAnchor switch { "middle" => .5D, "bottom" => 1D, _ => 0D } : 0D;

    /// <summary>
    /// A box that resizes to its text without wrapping it is as wide as its longest line. It keeps the side its
    /// position aligns; the value is the share of the change on the left.
    /// </summary>
    private static double? GetNativeUnwrappedTextBoxAnchor(WordTextBox box) {
        OfficeXmlNode body = box.TextBodyPropertiesNode();
        if (body.IsNone || body.Attr("wrap") != "none" || body.Child(WordXml.A, "spAutoFit").IsNone) return null;
        return box.AnchorNode() is { Exists: true } anchor && WordConverterNodes.TryReadDrawingLayout(box.DrawingNode(), out WordDrawingLayoutInfo layout)
            ? layout.HorizontalAlignment switch { "center" => .5D, "right" => 1D, _ => 0D } : null;
    }

    /// <summary>Leaves paint that the fixed canvas cannot reproduce on the explicitly approximated route.</summary>
    private static bool HasNativeUnsupportedRunningTextBoxPaint(OfficeXmlNode properties) {
        if (properties.IsNone) return false;
        if (properties.Child(WordXml.A, "effectDag").HasChildren() ||
            properties.Child(WordXml.A, "scene3d").Exists || properties.Child(WordXml.A, "sp3d").Exists) return true;
        OfficeXmlNode parent = properties.Parent;
        OfficeXmlNode reference = parent.IsNone ? default : parent.Child(WordXml.Wps, "style");
        // The frame casts an outer shadow, its own or the one of its theme, and no other effect.
        OfficeXmlNode effects = properties.Child(WordXml.A, "effectLst");
        if (effects.IsNone && StyleReferenceIndex(reference, "effectRef") is > 0U and var effectStyle) {
            effects = GetNativeThemeEffects(properties, effectStyle);
            if (effects.IsNone || effects.Parent.Child(WordXml.A, "scene3d").Exists || effects.Parent.Child(WordXml.A, "sp3d").Exists) return true;
        }
        if (effects.Exists && effects.Elements().Any(effect => !effect.Is(WordXml.A, "outerShdw") || IsNativeReshapedShadow(effect))) return true;
        // Direct fills override the theme fill. The style mapper resolves direct scheme colors,
        // but does not resolve the theme's fill/line style matrix.
        if (properties.Child(WordXml.A, "noFill").IsNone && properties.Child(WordXml.A, "solidFill").IsNone &&
            StyleReferenceIndex(reference, "fillRef") is > 0U) return true;
        OfficeXmlNode outline = properties.Child(WordXml.A, "ln");
        if (outline.Exists && outline.Child(WordXml.A, "noFill").Exists) return false;
        // A direct outline color leaves only the width to the theme's line style, when that line is a plain one.
        if (StyleReferenceIndex(reference, "lnRef") is > 0U &&
            (outline.Child(WordXml.A, "solidFill").IsNone ||
             outline.Attr("w") == null && !IsNativePlainThemeOutline(GetNativeThemeOutline(properties)))) return true;
        if (outline.IsNone) return false;
        return outline.Child(WordXml.A, "gradFill").Exists || outline.Child(WordXml.A, "pattFill").Exists ||
            outline.Child(WordXml.A, "custDash").Exists ||
            outline.Child(WordXml.A, "prstDash").Attr("val") is { } dash && dash != "solid" ||
            outline.Attr("cmpd") is { } compound && compound != "sng" ||
            outline.Attr("algn") is { } alignment && alignment != "ctr" ||
            outline.Attr("cap") is { } cap && cap != "flat" ||
            outline.Child(WordXml.A, "round").Exists || outline.Child(WordXml.A, "bevel").Exists ||
            // A rectangle's square corners keep their miter unless the limit is below sqrt(2).
            outline.Child(WordXml.A, "miter").Attr("lim") is { } limit && !(WordXml.ParseInt32(limit) >= 141422) ||
            outline.Child(WordXml.A, "headEnd").Attr("type") is { } head && head != "none" ||
            outline.Child(WordXml.A, "tailEnd").Attr("type") is { } tail && tail != "none";

        static uint? StyleReferenceIndex(OfficeXmlNode style, string name) =>
            style.IsNone ? null : WordXml.ParseUInt32(style.Child(WordXml.A, name).Attr("idx"));
    }

    /// <summary>
    /// The corner radius of a rounded box: its <c>adj</c> guide (16667 by default) in hundred-thousandths
    /// of the shorter side, at most half of it. A plain rectangle has none.
    /// </summary>
    private static double GetNativePlacedTextBoxCornerRadius(OfficeXmlNode properties, double width, double height) {
        OfficeXmlNode geometry = properties.Child(WordXml.A, "prstGeom");
        if (geometry.Attr("prst") != "roundRect") return 0D;
        double adjust = 16667D;
        foreach (OfficeXmlNode guide in geometry.Child(WordXml.A, "avLst").Elements()) {
            if (TryReadNativeCornerAdjustment(guide, out double value)) adjust = Math.Max(0D, Math.Min(50000D, value));
        }
        double shorter = Math.Min(width, height);
        return Math.Min(shorter / 2D, shorter * adjust / 100000D);
    }

    /// <summary>
    /// Whether every guide of a preset is a plain <c>val</c> value. Other guide formulas need the shape's own
    /// guide arithmetic, so those boxes keep the bounded fallback instead of drawing a guessed radius.
    /// </summary>
    private static bool HasNativePlainCornerAdjustment(OfficeXmlNode geometry) =>
        geometry.Child(WordXml.A, "avLst").Elements().All(guide => TryReadNativeCornerAdjustment(guide, out _));

    private static bool TryReadNativeCornerAdjustment(OfficeXmlNode guide, out double value) {
        value = 0D;
        return guide.Attr("fmla") is { } formula && formula.StartsWith("val ", StringComparison.Ordinal) &&
            double.TryParse(formula.Substring(4), NumberStyles.Float, CultureInfo.InvariantCulture, out value);
    }

    /// <summary>The text of the first <c>wp14:</c> child with this name, or null when there is none.</summary>
    private static string? ChildTextOrNull(OfficeXmlNode element, string localName) {
        if (element.IsNone) return null;
        OfficeXmlNode child = element.Child(WordXml.Wp14, localName);
        return child.IsNone ? null : child.InnerText;
    }


    private static bool TryGetNativeRunningRelativeExtent(string? percentage, string? reference,
        double pageLength, double leadingMargin, double trailingMargin, ref double extent) {
        if (percentage == null) return true;
        if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(percentage, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ||
            double.IsNaN(value) || double.IsInfinity(value) || value < 0D) return false;
        if (value == 0D) return true;
        if (reference != "page" && reference != "margin") return false;
        extent = (reference == "page" ? pageLength : pageLength - leadingMargin - trailingMargin) * value / 100000D;
        return !double.IsNaN(extent) && !double.IsInfinity(extent);
    }

    /// <summary>Word sets the text inside the outline: half the line width beyond each inset.</summary>
    private static double GetNativePlacedTextBoxOutlineInset(OfficeShape? decoration) =>
        decoration?.StrokeColor != null ? decoration.StrokeWidth / 2D : 0D;

    /// <summary>The box's own fill and outline, painted under its text.</summary>
    private static OfficeShape? CreateNativePlacedTextBoxDecoration(WordTextBox box, NativePlacedTextBoxFrame frame) =>
        box.DrawingNode().IsNone ? CreateNativeVmlTextBoxDecoration(box, frame) : CreateNativeTextBoxDecoration(box, frame.Width, frame.Height, frame.CornerRadius);

    private static OfficeShape? CreateNativeTextBoxDecoration(WordTextBox box, double width, double height, double cornerRadius) =>
        CreateNativeTextBoxShape(box, width, height, cornerRadius, out _) is { } shape &&
        (shape.FillColor != null || shape.FillGradient != null || shape.StrokeColor != null && shape.StrokeWidth > 0D) ? shape : null;

    /// <summary>What draws the picture that fills a box inside an outline of any size, with the box's own outline, or null for a box with any other fill.</summary>
    private static Func<OfficeShape, OfficeDrawing>? PrepareNativeTextBoxPicture(WordTextBox box, NativePlacedTextBoxFrame frame,
        WordPdfExportOptions? options, ref int imageCount, out OfficeShape? outline) {
        outline = null;
        if (box.ShapePropertiesNode() is not { Exists: true } properties || properties.Child(WordXml.A, "blipFill").IsNone) return null;
        outline = CreateNativeTextBoxShape(box, frame.Width, frame.Height, frame.CornerRadius, out WordShape? source);
        return outline == null ? null : PrepareNativePictureFilledShape(source!, outline, options, ref imageCount);
    }

    private static OfficeShape? CreateNativeTextBoxShape(WordTextBox box, double width, double height, double cornerRadius, out WordShape? wordShape) {
        wordShape = null;
        OfficeXmlNode drawing = box.DrawingNode();
        OfficeXmlNode sourceRun = drawing.Ancestor(WordXml.W, "r");
        OfficeXmlNode sourceParagraph = sourceRun.Ancestor(WordXml.W, "p");
        if (sourceRun.IsNone || sourceParagraph.IsNone || drawing.IsNone) return null;
        wordShape = WordConverterNodes.CreateShape(box.Document, sourceParagraph, sourceRun, drawing);
        string? preset = box.ShapePropertiesNode().Child(WordXml.A, "prstGeom").Attr("prst");
        OfficeShape shape = cornerRadius > 0D
            ? OfficeShape.RoundedRectangle(width, height, cornerRadius)
            : preset is null ? CreateNativeCustomGeometryShape(box.ShapePropertiesNode(), width, height, false, false) ?? OfficeShape.Rectangle(width, height)
            : preset is "rect" or "roundRect" ? OfficeShape.Rectangle(width, height)
            : CreateNativeDrawingPresetShape(preset, width, height, false, false) ?? OfficeShape.Rectangle(width, height);
        shape.FillColor = null; shape.StrokeColor = null; shape.StrokeWidth = 0D;
        ApplyNativeShapeStyle(shape, wordShape, GetNativeDrawingThemeColors(GetNativeShapeSourcePart(wordShape)));
        if (shape.StrokeColor == null && HasNativeUnmappedTextBoxOutline(box.ShapePropertiesNode())) {
            shape.StrokeColor = OfficeColor.Black;
            shape.StrokeWidth = wordShape.StrokeWidthPoints ?? NativeTextBoxFallbackBorderPoints;
        }
        return shape;
    }
}
