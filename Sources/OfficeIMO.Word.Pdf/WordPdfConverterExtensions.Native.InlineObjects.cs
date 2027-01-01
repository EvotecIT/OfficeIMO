using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// Projects the inline charts and shapes of a paragraph that also holds text as inline runs, keyed by their
        /// drawing or VML node, so they flow with the text in source order the way Word lays them out.
        /// </summary>
        private static Dictionary<OfficeXmlNode, PdfCore.PdfTextRun> CreateNativeInlineObjects(WordParagraph paragraph,
            IReadOnlyList<WordParagraph> runs, WordPdfExportOptions? options, ref int imageCount, double? textWidth, bool supported,
            Func<IReadOnlyDictionary<OfficeXmlNode, NativeInlineObjectLine>?> measureLines, NativeFontMap? fontMap, bool inCell = false,
            NativeGroupTextLayout? layOutText = null) {
            var objects = new Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>();
            if (!supported) return objects;
            // Measuring reads every run of the paragraph.
            var lines = new Lazy<IReadOnlyDictionary<OfficeXmlNode, NativeInlineObjectLine>?>(measureLines);
            // Word cuts a chart at the top of its paragraph, as it cuts a picture, but draws shapes and groups whole.
            bool chartsAboveLine = PaintsNativePictureAboveLine(paragraph.Node());
            foreach (WordParagraph run in runs) {
                if (IsNativeHiddenTextRun(run, paragraph)) continue;
                foreach (WordChart chart in EnumerateNativeCharts(run)) {
                    OfficeXmlNode drawingNode = chart.DrawingNode();
                    if (drawingNode.Child(Wp, "inline").IsNone || objects.ContainsKey(drawingNode)) continue;
                    if (PrepareNativeChart(chart, options, "body paragraph chart") is { Width: > 0D, Height: > 0D } drawing)
                        objects[drawingNode] = CreateNativeInlineDrawingRun(drawing, drawingNode, LineOf(drawingNode), aboveLine: chartsAboveLine);
                }
                foreach (OfficeXmlNode groupDrawing in EnumerateNativeInlineGroups(run)) {
                    if (objects.ContainsKey(groupDrawing) || IsNativeHiddenShapeGroupDrawing(groupDrawing) ||
                        !WordConverterNodes.TryReadDrawingLayout(groupDrawing, out WordDrawingLayoutInfo layout) ||
                        layout.WidthPoints <= 0D || layout.HeightPoints <= 0D) continue;
                    OfficeXmlNode group = GetNativeDrawingShapeGroup(groupDrawing);
                    var scene = new NativeGroupScene(layout.WidthPoints, layout.HeightPoints,
                        IsNativeCanvasDrawing(groupDrawing) && !DrawsNativeCanvasText(run, groupDrawing) ? null : layOutText);
                    if (TryAddNativeGroup(scene, group, run, groupDrawing, options, ref imageCount) ||
                        inCell && TryAddNativePartialGroup(ref scene, group, run, groupDrawing, options, ref imageCount))
                        objects[groupDrawing] = CreateNativeInlineDrawingRun(scene.HasText ? new OfficeDrawing(scene.Width, scene.Height) : scene.Drawing, groupDrawing,
                            LineOf(groupDrawing), scene.HasText ? scene : null);
                }
                foreach (OfficeXmlNode diagram in EnumerateNativeInlineSmartArt(run)) {
                    if (objects.ContainsKey(diagram) || IsNativeHiddenShapeGroupDrawing(diagram)) continue;
                    // Other paragraphs give the diagram a line of its own, as they do one wider than the text.
                    if (!inCell && (GetNativePlacedSmartArtGroup(paragraph, run, diagram, options).IsNone ||
                        !WordConverterNodes.TryReadDrawingLayout(diagram, out WordDrawingLayoutInfo size) || size.WidthPoints > textWidth)) continue;
                    if (CreateNativeSmartArtDrawing(run, diagram, options, inCell ? "body table SmartArt" : "body paragraph SmartArt", isHeaderFooter: false, reportDiagnostics: inCell, ref imageCount, fontMap, reportSimplified: true) is { } drawing)
                        objects[diagram] = CreateNativeInlineDrawingRun(drawing, diagram, LineOf(diagram));
                }
                foreach (WordShape shape in run.NativeShapes()) {
                    OfficeXmlNode key = GetNativeInlineShapeKey(shape);
                    if (key.IsNone || objects.ContainsKey(key) || shape.Hidden == true) continue;
                    // A straight line has no extent across it, and still sits on its text line.
                    if (GetNativeShapeDimensions(shape) is not { } size || size.Width <= 0D && size.Height <= 0D) continue;
                    if (CreateNativeShape(shape) is not { } nativeShape) continue;
                    OfficeDrawing drawing = CreateNativePictureFilledShape(shape, nativeShape, options, ref imageCount) ??
                        new OfficeDrawing(Math.Max(size.Width, MinimumNativeShapeSceneExtent), Math.Max(size.Height, MinimumNativeShapeSceneExtent)).AddShape(nativeShape, 0D, 0D);
                    objects[key] = CreateNativeInlineDrawingRun(TurnNativeInlineShape(drawing, shape), key, LineOf(key),
                        hangs: HangsNativeShapeFromLine(shape), outlineRoom: GetNativeVmlOutlineRoom(shape, nativeShape));
                }
            }
            return objects;

            NativeInlineObjectLine LineOf(OfficeXmlNode node) => lines.Value?.TryGetValue(node, out NativeInlineObjectLine line) == true ? line : default;
        }

        /// <summary>
        /// An inline chart or shape whose run is underlined, struck or a tracked change. Word draws that as for a word, so the
        /// object stands in a line of text also when the paragraph holds nothing else. A horizontal line across the text is no such object.
        /// </summary>
        private static bool HasNativeDecoratedInlineObject(WordParagraph run, WordParagraph paragraph, NativeDocumentDefaults defaults, NativeFontMap? fontMap) =>
            (EnumerateNativeCharts(run).Any(chart => chart.DrawingNode().Child(Wp, "inline").Exists) ||
                run.NativeShapes().Any(shape => shape.Hidden != true && GetNativeInlineShapeKey(shape).Exists && CreateNativeHorizontalLineStyle(shape) == null)) &&
            !IsNativeHiddenTextRun(run, paragraph) &&
            CreateNativeCellTextRun(string.Empty, run, nativeDefaults: defaults, nativeFontMap: fontMap) is var style &&
            (style.Underline || style.Strikethrough || style.LayoutAnchor != null);

        private static double? GetNativeSectionTextWidth(WordSection? section, global::OfficeIMO.OfficePageSize pageSize, WordPdfExportOptions? options) {
            if (section == null) return null;
            global::OfficeIMO.OfficeInsets margins = GetNativeMargins(section, options, (0D, 0D));
            return pageSize.Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints();
        }

        private static IEnumerable<OfficeXmlNode> EnumerateNativeInlineGroups(WordParagraph run) =>
            run.EffectiveRunContentNodes().Where(node => node.IsW("drawing") && node.Child(Wp, "inline").Exists && IsNativeShapeGroupDrawing(node));

        private static IEnumerable<OfficeXmlNode> EnumerateNativeInlineSmartArt(WordParagraph run) =>
            run.EffectiveRunContentNodes().Where(node => IsNativeSmartArtDrawing(node) && node.Child(Wp, "inline").Exists);

        /// <summary>
        /// Places a drawing in its line of text. Like an inline picture, it stands on its bottom effect extent, raised or lowered
        /// with its run, and the other extents keep the text around it clear. It keeps its size past the end of a line, page or
        /// cell, and stands out of the top of an exact line that is lower, unless it is a chart or hangs from the line. The part of an outline that lies outside its size takes no room.
        /// </summary>
        private static PdfCore.PdfTextRun CreateNativeInlineDrawingRun(OfficeDrawing drawing, OfficeXmlNode node, NativeInlineObjectLine line = default,
            NativeGroupScene? scene = null, PdfCore.PdfCanvasFlowItem? content = null, double outline = 0D,
            bool aboveLine = true, bool hangs = false, (double Right, double Bottom) outlineRoom = default) {
            OfficeXmlNode inline = node.Child(Wp, "inline");
            double top = GetNativeInlineEffectExtent(inline, "t"), bottom = GetNativeInlineEffectExtent(inline, "b");
            // The text of a group is laid out with its shapes, in place of a drawing.
            PdfCore.PdfPageCanvas? canvas = scene == null ? null : new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            if (canvas != null) scene!.Paint(canvas);
            return PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineImage(drawing,
                global::OfficeIMO.OfficeLength.Points(drawing.Width), global::OfficeIMO.OfficeLength.Points(drawing.Height),
                null, global::OfficeIMO.OfficeLength.Points(bottom + ReadNativeInlinePosition(node))) {
                AllowFrameOverflow = true, PaintsAboveExactLine = aboveLine, HangsFromExactLine = hangs, FrameContent = content,
                SpaceAbove = line.RoomAbove(drawing.Height - 2D * outline + top + bottom + outlineRoom.Bottom), LeadingBelow = line.LeadingBelow, LeadingWhenWrapped = line.WrappedLeading,
                Canvas = canvas == null ? null : new PdfCore.PdfCanvasBlock(canvas.Items)
            }
                .WithFrameMargin(GetNativeInlineEffectExtent(inline, "l") - outline, top - outline, GetNativeInlineEffectExtent(inline, "r") - outline + outlineRoom.Right, outlineRoom.Bottom - outline));
        }

        /// <summary>Whether a shape hangs from the top of its line, as an old VML shape does unless its anchor is locked.</summary>
        private static bool HangsNativeShapeFromLine(WordShape shape) =>
            shape.DrawingNode().IsNone && !shape.VmlShapeNode.Elements().Any(node => node.LocalName == "anchorlock");

        /// <summary>
        /// The room that the outline of a VML shape takes to the right of the shape and below it: the width of the outline,
        /// with the whole rounded up to a pixel. The outline of a DrawingML shape takes none.
        /// </summary>
        private static (double Right, double Bottom) GetNativeVmlOutlineRoom(WordShape shape, OfficeShape drawn) {
            if (shape.DrawingNode().Exists || drawn.StrokeColor == null || !(drawn.StrokeWidth > 0D) || !(drawn.Width > 0D) || !(drawn.Height > 0D)) return default;
            return (Room(drawn.Width), Room(drawn.Height));

            double Room(double size) => Math.Ceiling((size + drawn.StrokeWidth) / .75D - .01D) * .75D - size;
        }

        /// <summary>
        /// The node that identifies a shape placed in line with text: the <c>w:drawing</c> of an inline DrawingML
        /// shape, or a VML shape without absolute positioning. Floating shapes return <see cref="OfficeXmlNode.None"/>.
        /// </summary>
        private static OfficeXmlNode GetNativeInlineShapeKey(WordShape shape) {
            OfficeXmlNode drawing = shape.DrawingNode();
            if (!drawing.IsNone) return drawing.Child(Wp, "inline").IsNone ? default : drawing;
            OfficeXmlNode vml = shape.VmlShapeNode;
            if (vml.IsNone) return default;
            return ParseNativeVmlStyle(vml.Attr("style")).TryGetValue("position", out string? position) &&
                string.Equals(position, "absolute", StringComparison.OrdinalIgnoreCase) ? default : vml;
        }

        /// <summary>Finds the charts, groups and shapes of a run with their source nodes, in the order they stand in it.</summary>
        private static bool TryGetNativeInlineObject(IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineObjects,
            WordParagraph run, out List<(OfficeXmlNode Node, PdfCore.PdfTextRun Object)> objects) {
            objects = new List<(OfficeXmlNode, PdfCore.PdfTextRun)>();
            if (inlineObjects == null || inlineObjects.Count == 0) return false;
            if (TryGetNativeInlineTextBox(inlineObjects, run, out OfficeXmlNode boxNode, out PdfCore.PdfTextRun? box)) {
                objects.Add((boxNode, box!));
                return true;
            }
            foreach (OfficeXmlNode node in EnumerateNativeCharts(run).Select(chart => chart.DrawingNode())
                .Concat(EnumerateNativeInlineGroups(run)).Concat(EnumerateNativeInlineSmartArt(run)).Concat(run.NativeShapes().Select(GetNativeInlineShapeKey)))
                if (node.Exists && inlineObjects.TryGetValue(node, out PdfCore.PdfTextRun? inline)) objects.Add((node, inline));
            if (objects.Count > 1) {
                List<OfficeXmlNode> order = run.EffectiveRunContentNodes().SelectMany(child => child.DescendantElements().Prepend(child)).ToList();
                objects = objects.OrderBy(entry => order.IndexOf(entry.Node)).ToList();
            }
            return objects.Count > 0;
        }

        /// <summary>Whether a run that holds both text and a drawing has its text first.</summary>
        private static bool IsNativeRunTextBeforeDrawing(WordParagraph run) {
            foreach (OfficeXmlNode child in run.RunNode().Elements()) {
                if (child.IsW("t")) return true;
                if (child.IsW("drawing") || child.IsW("pict") || child.IsW("object") || child.LocalName == "AlternateContent") return false;
            }
            return false;
        }
    }
}
