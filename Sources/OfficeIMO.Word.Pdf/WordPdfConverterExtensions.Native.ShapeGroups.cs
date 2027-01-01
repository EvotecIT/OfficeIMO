using System.Globalization;
using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private const string NativeWordGroupNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
        private const string NativeWordShapeNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

        private static bool HasNativeParagraphShapeGroups(IReadOnlyList<WordParagraph> runs) =>
            runs.Any(run => run.EffectiveRunContentNodes().SelectMany(child => child.DescendantElements().Prepend(child))
                .Any(child => child.Is(V, "group") || IsNativeShapeGroupElement(child)));

        /// <summary>Projects a group as one object, retaining its child coordinate system and paragraph anchor.</summary>
        private static bool RenderNativeParagraphShapeGroups(INativePdfFlow pdf, WordParagraph paragraph,
            IReadOnlyList<WordParagraph> runs, global::OfficeIMO.OfficeAlignment align, WordPdfExportOptions? options, PdfCore.PdfParagraphStyle style, ref int imageCount, NativeObjectParagraphSpacing? paragraphSpacing,
            bool runningStory = false, WordSection? anchorSection = null,
            IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineObjects = null, NativeGroupTextLayout? layOutText = null) =>
            ProjectNativeParagraphShapeGroups(pdf.PageSize, paragraph, runs, options, style,
                scene => RenderNativeFlowObject(pdf, paragraphSpacing,
                    flow => flow.Drawing(scene, align, spacingAfter: 0D)), ref imageCount, runningStory, anchorSection,
                (canvas, width, height, margins) => RenderNativeFlowObject(pdf, paragraphSpacing,
                    flow => RenderNativeInlineGroupCanvas(flow, canvas, width, height, margins.Left.ToPoints(),
                        pdf.PageSize.Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints(), align, style)),
                picture => RenderNativeImage(pdf, picture, align, options, "inline shape group fallback picture", paragraphSpacing: paragraphSpacing), inlineObjects, layOutText);

        private static bool HasNativeRunningShapeGroupAnchor(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph,
            IReadOnlyList<WordParagraph> runs, WordPdfExportOptions? options) {
            var style = new PdfCore.PdfParagraphStyle();
            int imageCount = 0;
            // Keep cancellation, image limits and resource policy, while keeping
            // this read-only preparation's warnings out of the real operation.
            ProjectNativeParagraphShapeGroups(pageSize, paragraph, runs, options?.CloneForProjection(), style,
                null, ref imageCount, runningStory: true, layOutText: SkipNativeGroupText);
            return style.AnchoredCanvas != null;
        }

        // Both the renderer and the pre-report classification prepare the same
        // supported canvas. Only the renderer supplies a flow-object callback.
        private static bool ProjectNativeParagraphShapeGroups(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph,
            IReadOnlyList<WordParagraph> runs, WordPdfExportOptions? options, PdfCore.PdfParagraphStyle style,
            Action<OfficeDrawing>? renderFlowObject, ref int imageCount, bool runningStory = false, WordSection? anchorSection = null,
            Action<PdfCore.PdfPageCanvas, double, double, global::OfficeIMO.OfficeInsets>? renderFlowCanvas = null,
            Func<WordImage, bool>? renderFallbackPicture = null,
            IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineObjects = null, NativeGroupTextLayout? layOutText = null) {
            bool renderedFlowObject = false;
            foreach (NativeShapeGroupSource source in EnumerateNativeVisibleShapeGroups(paragraph, runs, options)) {
                if (source.Legacy.Exists) {
                    RenderNativeLegacyBodyGroup(pageSize, paragraph, source.Legacy, options, style, ref imageCount);
                    continue;
                }
                WordParagraph run = source.Run;
                OfficeXmlNode drawing = source.Drawing;
                if (inlineObjects?.ContainsKey(drawing) == true) continue;
                OfficeXmlNode group = source.Group;
                if (group.IsNone || !TryReadNativeDrawingLayout(paragraph._document, drawing, out WordDrawingLayoutInfo layout)) continue;
                options?.CancellationToken.ThrowIfCancellationRequested();
                if (layout.WidthPoints <= 0D || layout.HeightPoints <= 0D) {
                    WarnNativeGroup(options, "native-shape-group-unsupported", "The shape group has no renderable extent.");
                    continue;
                }

                // A group in the line of text draws its boxes where its VML copy would.
                bool inline = layout.Placement == WordDrawingPlacementKind.Inline;
                bool placesInline = inline && !runningStory && renderFlowCanvas != null && IsNativePlainBodyParagraph(paragraph) &&
                    paragraph.GetBodySection() is { } flowSection && !HasNativeMultipleColumns(flowSection);
                var scene = new NativeGroupScene(layout.WidthPoints, layout.HeightPoints, inline && !placesInline ? null : layOutText) { IsDiagram = !IsNativeShapeGroupDrawing(drawing) };
                bool native = TryAddNativeGroup(scene, group, run, drawing, options, ref imageCount);
                // Without a copy to draw instead, only the parts that cannot be drawn are left out.
                if (!native && GetNativeGroupVmlFallback(drawing).IsNone && GetNativeGroupFallbackPicture(paragraph._document, drawing) == null)
                    native = TryAddNativePartialGroup(ref scene, group, run, drawing, options, ref imageCount);
                if (inline) {
                    if (native && scene.HasText) {
                        var textCanvas = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
                        // Like a picture, the group stands in its line with its effect extents.
                        OfficeXmlNode frame = drawing.Child(Wp, "inline");
                        double left = GetNativeInlineEffectExtent(frame, "l"), top = GetNativeInlineEffectExtent(frame, "t");
                        textCanvas.Effect(OfficeTransform.Translate(left, top), 1D, scene.Paint);
                        renderFlowCanvas!(textCanvas, left + scene.Width + GetNativeInlineEffectExtent(frame, "r"),
                            top + scene.Height + GetNativeInlineEffectExtent(frame, "b"), GetNativeMargins(paragraph.GetBodySection()!, options));
                        renderedFlowObject = true;
                    } else if (native && renderFlowCanvas != null && (paragraph.GetBodySection() ?? anchorSection) is { } wideSection &&
                        scene.Width > GetNativeSectionTextWidth(wideSection, pageSize, options)) {
                        global::OfficeIMO.OfficeInsets wideMargins = GetNativeMargins(wideSection, options, (0D, 0D));
                        // Word lets a group wider than the text run past the margin at its own size.
                        var wideCanvas = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
                        scene.Paint(wideCanvas);
                        renderFlowCanvas(wideCanvas, scene.Width, scene.Height, wideMargins);
                        renderedFlowObject = true;
                    } else if (native) {
                        renderFlowObject?.Invoke(scene.Drawing);
                        renderedFlowObject = true;
                    } else if (!runningStory && IsNativePlainBodyParagraph(paragraph) && paragraph.GetBodySection() is { } inlineSection &&
                        !HasNativeMultipleColumns(inlineSection) && GetNativeGroupVmlFallback(drawing) is { Exists: true } inlineFallback) {
                        // The group's VML copy draws its pictures and text boxes at the group's own size.
                        CountNativeVmlGroupImages(inlineFallback, options, ref imageCount);
                        var inlineCanvas = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
                        if (RenderNativeGroupVmlFallback(inlineCanvas, paragraph._document, inlineFallback, 0D, 0D, scene.Width, scene.Height, pageSize, options)) {
                            renderFlowCanvas?.Invoke(inlineCanvas, scene.Width, scene.Height, GetNativeMargins(inlineSection, options));
                            renderedFlowObject = true;
                            WarnNativeGroup(options, "native-shape-group-vml-fallback", "The shape group was rendered through its VML fallback because its DrawingML geometry or transforms are unsupported.");
                        } else WarnNativeGroup(options, "native-shape-group-unsupported", "The shape group's VML fallback produced no visible content.");
                    } else if (GetNativeGroupFallbackPicture(paragraph._document, drawing) is { } picture) {
                        // Word keeps a picture of the group for consumers that cannot draw it; the group's text boxes
                        // and connectors appear there at the group's own size.
                        if (++imageCount > (options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph))
                            throw ImageLimit(options);
                        if (renderFallbackPicture != null) renderedFlowObject |= renderFallbackPicture(picture);
                    }
                    else WarnNativeGroup(options, "native-shape-group-unsupported", "The inline shape group contains unsupported geometry or transforms.");
                    continue;
                }

                if (!runningStory && (!layout.BehindDocument || layout.WrapKind != WordDrawingWrapKind.None) &&
                    TryAddNativeBodyShapeGroup(pageSize, paragraph, drawing, layout, native ? scene : null, options, style, ref imageCount, anchorSection)) continue;
                // A header or footer story stacks its in-front groups over its own text, as Word does.
                if (!TryGetNativeGroupPosition(pageSize, paragraph, layout, options, out double x, out double y,
                        out bool paragraphRelative, out double? horizontalMarginOrigin, out PdfCore.PdfVerticalMarginAnchor? verticalMargins, drawing, allowInFrontOfText: runningStory, anchorSection) ||
                    !TryReadNativeRunningGroupExclusion(drawing, layout, out PdfCore.PdfImageTextExclusion? exclusion)) {
                    if (native && !scene.HasText) {
                        renderFlowObject?.Invoke(scene.Drawing);
                        renderedFlowObject = true;
                        WarnNativeGroup(options, "native-shape-group-flowed", "The shape group's anchor is outside the fixed-placement contract; it was placed in document flow.");
                    } else WarnNativeGroup(options, "native-shape-group-unsupported", "The shape group's geometry and anchor could not be mapped.");
                    continue;
                }

                var canvas = new PdfCore.PdfPageCanvas();
                PdfCore.PdfAnchoredImagePosition? wrapped = null;
                PdfCore.PdfTextColumnAnchor? column = CreateNativeTextColumnAnchor(drawing, layout, paragraph.Parent as WordSection, pageSize,
                    paragraph.Parent is WordSection columnSection ? GetNativeMargins(columnSection, options) : default);
                if (exclusion != null) {
                    // A wrapping group is painted from its own corner; layout places it once and keeps text out of it.
                    wrapped = new PdfCore.PdfAnchoredImagePosition(x, y, horizontalMarginOrigin.HasValue, horizontalMarginOrigin ?? 0D, paragraphRelative, FollowsLine: FollowsNativeLine(paragraph._document, drawing, layout), VerticalMargins: verticalMargins, Column: column);
                    x = y = 0D;
                }
                // The group may start above or left of the page; the translated child canvas accepts that signed origin.
                if (native) canvas.Effect(OfficeTransform.Translate(x, y), 1D, scene.Paint);
                else {
                    OfficeXmlNode fallback = GetNativeGroupVmlFallback(drawing);
                    if (fallback.IsNone) {
                        WarnNativeGroup(options, "native-shape-group-unsupported", "The shape group contains unsupported geometry or transforms and has no VML fallback.");
                        continue;
                    }
                    CountNativeVmlGroupImages(fallback, options, ref imageCount);
                    (double cw, double ch) = GetNativeVmlCoordSize(fallback, scene.Width, scene.Height);
                    (double cx, double cy) = GetNativeVmlCoordOrigin(fallback);
                    bool rendered = false;
                    if (paragraphRelative || horizontalMarginOrigin != null || verticalMargins != null || wrapped != null) {
                        // The paragraph's page position is known only after pagination, and a margin-anchored group can
                        // still be shifted by mirrored margins, so the group keeps its own frame until then.
                        var frame = new NativeVmlFrame(0D, 0D, scene.Width, scene.Height, cw, ch, cx, cy);
                        canvas.Effect(OfficeTransform.Translate(x, y), 1D, target =>
                            rendered = RenderNativeVmlCoverChildren(target, paragraph._document, fallback.Elements(),
                                frame, pageSize.Width.ToPoints(), pageSize.Height.ToPoints(), options));
                    } else {
                        // Children are placed at their page position, so visibility and clipping use the page bounds.
                        var frame = new NativeVmlFrame(x, y, scene.Width, scene.Height, cw, ch, cx, cy);
                        rendered = RenderNativeVmlCoverChildren(canvas, paragraph._document, fallback.Elements(),
                            frame, pageSize.Width.ToPoints(), pageSize.Height.ToPoints(), options);
                    }
                    if (!rendered) {
                        WarnNativeGroup(options, "native-shape-group-unsupported", "The shape group's VML fallback produced no visible content.");
                        continue;
                    }
                    WarnNativeGroup(options, "native-shape-group-vml-fallback", "The shape group was rendered through its VML fallback because its DrawingML geometry or transforms are unsupported.");
                }
                if (wrapped is { } position) {
                    var combined = new PdfCore.PdfPageCanvas();
                    if (style.AnchoredCanvas != null) combined.AddItems(style.AnchoredCanvas.Items);
                    combined.AddItems(new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasAnchoredImageItem(drawing,
                        new PdfCore.PdfCanvasBlock(new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasInFrontOfTextItem(canvas.Items, layout.RelativeHeight) }),
                        scene.Width, scene.Height, position, exclusion!) });
                    style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(combined.Items);
                    continue;
                }
                AddNativeGroupCanvas(style, canvas, paragraphRelative, layout.RelativeHeight, horizontalMarginOrigin,
                    inFrontOfText: !layout.BehindDocument, lineCharacter: GetNativeAnchorLineCharacter(paragraph._document, drawing), followsLine: FollowsNativeLine(paragraph._document, drawing, layout), verticalMargins: verticalMargins, column: column);
            }
            return renderedFlowObject;
        }

        private readonly record struct NativeShapeGroupSource(WordParagraph Run, OfficeXmlNode Drawing, OfficeXmlNode Legacy, OfficeXmlNode Group = default);

        /// <summary>The <c>wpg:wgp</c> or <c>wpc:wpc</c> a drawing's graphic data holds, or <see cref="OfficeXmlNode.None"/>.</summary>
        private static OfficeXmlNode GetNativeDrawingShapeGroup(OfficeXmlNode drawing) {
            OfficeXmlNode graphicData = drawing.FirstDescendantSkippingExtLst(A, "graphicData");
            return graphicData.IsNone ? default : graphicData.Elements()
                .FirstOrDefault(IsNativeShapeGroupElement);
        }

        /// <summary>
        /// The shape groups Word draws for a paragraph: DrawingML groups, stored drawings of diagrams and outermost VML groups of
        /// visible runs, from the markup-compatibility branch Word selects, that are not hidden
        /// themselves. Counting, eligibility and painting all read this one list.
        /// </summary>
        private static IEnumerable<NativeShapeGroupSource> EnumerateNativeVisibleShapeGroups(WordParagraph paragraph,
            IEnumerable<WordParagraph> runs, WordPdfExportOptions? options = null) {
            foreach (WordParagraph run in runs) {
                if (IsNativeHiddenTextRun(run, paragraph)) continue;
                foreach (OfficeXmlNode content in run.EffectiveRunContentNodes()) {
                    if (content.IsW("drawing")) {
                        if (IsNativeShapeGroupDrawing(content) && !IsNativeHiddenShapeGroupDrawing(content))
                            yield return new NativeShapeGroupSource(run, content, default, GetNativeDrawingShapeGroup(content));
                        else if (GetNativePlacedSmartArtGroup(paragraph, run, content, options) is { Exists: true } diagram && !IsNativeHiddenShapeGroupDrawing(content))
                            yield return new NativeShapeGroupSource(run, content, default, diagram);
                        continue;
                    }
                    IEnumerable<OfficeXmlNode> legacyGroups = content.DescendantElements(V, "group");
                    if (content.Is(V, "group")) legacyGroups = legacyGroups.Prepend(content);
                    foreach (OfficeXmlNode legacy in legacyGroups) {
                        if (legacy.Ancestor(V, "group").Exists || IsNativeVmlHidden(legacy) || !IsNativeSelectedBranchContent(legacy, content) ||
                            legacy.Ancestor(W, "p") != paragraph.Node()) continue;
                        yield return new NativeShapeGroupSource(run, default, legacy);
                    }
                }
            }
        }

        /// <summary>A DrawingML group is hidden through its drawing's properties or the group's own non-visual properties.</summary>
        private static bool IsNativeHiddenShapeGroupDrawing(OfficeXmlNode drawing) {
            OfficeXmlNode anchor = drawing.Child(Wp, "anchor");
            OfficeXmlNode properties = anchor.IsNone ? default : anchor.Child(Wp, "docPr");
            if (properties.IsNone && drawing.Child(Wp, "inline") is { IsNone: false } inline) properties = inline.Child(Wp, "docPr");
            if (ParseBoolean(properties.Attr("hidden")) == true) return true;
            OfficeXmlNode group = GetNativeDrawingShapeGroup(drawing);
            return group.Exists && group.Elements().FirstOrDefault(child => child.LocalName == "cNvPr") is { IsNone: false } groupProperties &&
                ReadNativeOnOffAttribute(groupProperties, "hidden");
        }

        private static bool ReadNativeOnOffAttribute(OfficeXmlNode element, string name) =>
            element.Attr(name) is "1" or "true" or "on";

        /// <summary>Every markup-compatibility branch between the element and the run content is the one Word selects.</summary>
        private static bool IsNativeSelectedBranchContent(OfficeXmlNode element, OfficeXmlNode stop) {
            OfficeXmlNode stopParent = stop.Parent;
            for (OfficeXmlNode node = element.Parent; node.Exists && node != stopParent; node = node.Parent) {
                if ((node.Is(Mc, "Choice") || node.Is(Mc, "Fallback")) && node.Parent is { IsNone: false } alternate &&
                    alternate.Is(Mc, "AlternateContent") && WordConverterNodes.SelectAlternateContentBranch(alternate) != node) return false;
            }
            return true;
        }

        private static void AddNativeGroupCanvas(PdfCore.PdfParagraphStyle style, PdfCore.PdfPageCanvas canvas,
            bool paragraphRelative, long zOrder, double? horizontalMarginOrigin = null, bool inFrontOfText = false, bool fromFirstLine = false, int lineCharacter = 0, bool followsLine = false,
            PdfCore.PdfVerticalMarginAnchor? verticalMargins = null, PdfCore.PdfTextColumnAnchor? column = null) {
            var combined = new PdfCore.PdfPageCanvas();
            if (style.AnchoredCanvas != null) combined.AddItems(style.AnchoredCanvas.Items);
            IReadOnlyList<PdfCore.PdfCanvasItem> items = FollowNativeVerticalMargins(canvas.Items, verticalMargins);
            if (horizontalMarginOrigin.HasValue)
                items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasMarginAnchorItem(items, horizontalMarginOrigin.Value) { FollowsLine = followsLine, Column = column } };
            if (paragraphRelative)
                items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasParagraphAnchorItem(items, fromFirstLine, lineCharacter) };
            items = new PdfCore.PdfCanvasItem[] { inFrontOfText
                ? new PdfCore.PdfCanvasInFrontOfTextItem(items, zOrder)
                : new PdfCore.PdfCanvasBehindTextItem(items, zOrder) };
            SetNativeAnchorCharacter(items, lineCharacter);
            combined.AddItems(items);
            style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(combined.Items);
        }

        private static void RenderNativeLegacyBodyGroup(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph, OfficeXmlNode group,
            WordPdfExportOptions? options, PdfCore.PdfParagraphStyle style, ref int imageCount) {
            Dictionary<string, string> vmlStyle = ParseNativeVmlStyle(group.Attr("style"));
            if (IsNativeVmlHidden(group)) return;
            long zIndex = 0;
            bool supportedLayer = vmlStyle.TryGetValue("z-index", out string? z) &&
                long.TryParse(z, NumberStyles.Integer, CultureInfo.InvariantCulture, out zIndex) && zIndex < 0;
            bool pageX = vmlStyle.TryGetValue("mso-position-horizontal-relative", out string? horizontal) && horizontal == "page";
            bool pageY = vmlStyle.TryGetValue("mso-position-vertical-relative", out string? vertical) && vertical == "page";
            if (!supportedLayer || !pageX || (!pageY && vertical != null && vertical != "text")) {
                WarnNativeGroup(options, "native-shape-group-unsupported", "The legacy shape group's anchor is outside the non-wrapping behind-text placement contract.");
                return;
            }
            CountNativeVmlGroupImages(group, options, ref imageCount);
            var frame = new NativeVmlFrame(0D, 0D, pageSize.Width.ToPoints(), pageSize.Height.ToPoints(),
                pageSize.Width.ToPoints(), pageSize.Height.ToPoints(), 0D, 0D);
            var canvas = new PdfCore.PdfPageCanvas();
            if (RenderNativeVmlGroup(canvas, paragraph._document, group, frame, pageSize.Width.ToPoints(), pageSize.Height.ToPoints(), options))
                AddNativeGroupCanvas(style, canvas, paragraphRelative: !pageY, zOrder: zIndex);
            else WarnNativeGroup(options, "native-shape-group-unsupported", "The legacy shape group produced no visible content.");
        }

        /// <summary>The VML copy Word keeps of a group drawing, or <see cref="OfficeXmlNode.None"/>.</summary>
        private static OfficeXmlNode GetNativeGroupVmlFallback(OfficeXmlNode drawing) {
            OfficeXmlNode choice = drawing.Ancestor(Mc, "Choice");
            OfficeXmlNode fallback = choice.IsNone ? default : choice.Parent.Child(Mc, "Fallback");
            return fallback.IsNone ? default : fallback.FirstDescendantElement(V, "group");
        }

        private static bool RenderNativeGroupVmlFallback(PdfCore.PdfPageCanvas canvas, WordDocument document, OfficeXmlNode fallback,
            double x, double y, double width, double height, global::OfficeIMO.OfficePageSize pageSize, WordPdfExportOptions? options) {
            (double cw, double ch) = GetNativeVmlCoordSize(fallback, width, height);
            (double cx, double cy) = GetNativeVmlCoordOrigin(fallback);
            return RenderNativeVmlCoverChildren(canvas, document, fallback.Elements(), new NativeVmlFrame(x, y, width, height, cw, ch, cx, cy),
                pageSize.Width.ToPoints(), pageSize.Height.ToPoints(), options);
        }

        private static bool HasNativeMultipleColumns(WordSection section) =>
            section.Node().WChild("cols") is { IsNone: false } columns &&
            (WordXml.ParseInt16(columns.WAttr("num")) > 1 || columns.Elements().Count() > 1);

        /// <summary>An inline group stands on its own line, which is as tall as the group.</summary>
        private static void RenderNativeInlineGroupCanvas(INativePdfFlow pdf, PdfCore.PdfPageCanvas canvas, double width, double height,
            double marginLeft, double contentWidth, global::OfficeIMO.OfficeAlignment align, PdfCore.PdfParagraphStyle paragraphStyle) {
            double indent = paragraphStyle.IndentStart.ToPoints() + paragraphStyle.FirstLineIndent.ToPoints();
            double free = contentWidth - paragraphStyle.IndentEnd.ToPoints() - width;
            double x = align == global::OfficeIMO.OfficeAlignment.Center ? (free + paragraphStyle.IndentStart.ToPoints()) / 2D
                : align == global::OfficeIMO.OfficeAlignment.Right ? free : indent;
            var placed = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            placed.Effect(OfficeTransform.Translate(marginLeft + x, 0D), 1D, target => target.AddItems(canvas.Items));
            var style = new PdfCore.PdfParagraphStyle {
                SpacingBefore = global::OfficeIMO.OfficeLength.Zero, SpacingAfter = global::OfficeIMO.OfficeLength.Zero,
                KeepWithNext = paragraphStyle.KeepWithNext
            };
            AddNativeGroupCanvas(style, placed, paragraphRelative: true, zOrder: 0L, horizontalMarginOrigin: marginLeft, inFrontOfText: true);
            pdf.Paragraph(builder => builder.AddInlineBox(global::OfficeIMO.OfficeLength.Points(0.01D), global::OfficeIMO.OfficeLength.Points(height),
                borderWidth: global::OfficeIMO.OfficeLength.Zero), style: style);
        }

        /// <summary>The DrawingML picture in the markup-compatibility fallback of a group drawing, if it has one.</summary>
        private static WordImage? GetNativeGroupFallbackPicture(WordDocument document, OfficeXmlNode drawing) {
            OfficeXmlNode choice = drawing.Ancestor(Mc, "Choice");
            OfficeXmlNode fallback = choice.IsNone ? default : choice.Parent.Child(Mc, "Fallback");
            if (fallback.IsNone) return null;
            // Nested compatibility markup inside the fallback resolves to its selected branch, as Word reads it.
            foreach (OfficeXmlNode candidate in OfficeIMO.Word.OpenXml.WordStoryContent.Descendants(fallback)) {
                if (!candidate.Is(W, "drawing") || candidate.FirstDescendantElement(WordXml.Pic, "pic").IsNone) continue;
                return document.ImageView(candidate);
            }
            return null;
        }

        private static void CountNativeVmlGroupImages(OfficeXmlNode group, WordPdfExportOptions? options, ref int imageCount) {
            int imageLimit = options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph;
            foreach (OfficeXmlNode image in group.DescendantElements(V, "imagedata")) {
                options?.CancellationToken.ThrowIfCancellationRequested();
                if (image.Ancestors().Any(ancestor => (ancestor.Is(V, "shape") || ancestor.Is(V, "group")) &&
                        IsNativeVmlHidden(ancestor))) continue;
                if (++imageCount > imageLimit)
                    throw ImageLimit(options);
            }
        }

        private static void WarnNativeGroup(WordPdfExportOptions? options, string code, string message) {
            if (options != null) AddNativeExportWarning(options, code, "body paragraph shape group", message);
        }

        private static bool TryGetNativeGroupPosition(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph,
            WordDrawingLayoutInfo layout, WordPdfExportOptions? options, out double x, out double y,
            out bool paragraphRelative, out double? horizontalMarginOrigin, out PdfCore.PdfVerticalMarginAnchor? verticalMargins, OfficeXmlNode drawing, bool allowInFrontOfText = false, WordSection? anchorSection = null) {
            x = y = 0D;
            horizontalMarginOrigin = null;
            verticalMargins = null;
            paragraphRelative = layout.VerticalRelativeFrom == "paragraph";
            // A header or footer also places a group that wraps its text, by the group's rectangle.
            if (!allowInFrontOfText && (layout.WrapKind != WordDrawingWrapKind.None || !layout.BehindDocument)) return false;
            global::OfficeIMO.OfficeInsets margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(0D));
            WordSection? bodySection = paragraph.Parent as WordSection;
            WordSection? section = bodySection ?? anchorSection;
            // The layout moves the drawing from between the margins to the cell or text column it comes to stand in.
            OfficeXmlNode anchor = drawing.Child(Wp, "anchor");
            string? horizontal = layout.HorizontalRelativeFrom;
            if (horizontal == "column") {
                if (section == null) return false;
                horizontal = "margin";
            }
            if (horizontal is "margin" or "leftMargin" or "rightMargin" ||
                layout.VerticalRelativeFrom is "margin" or "topMargin" or "bottomMargin") {
                if (section == null) return false;
                // Header and footer stories read the authored margins: the expanded body margins are measured from them.
                margins = bodySection != null ? GetNativeMargins(bodySection, options) : GetNativeMargins(section, options, (0D, 0D));
            }
            if (horizontal == "margin") horizontalMarginOrigin = margins.Left.ToPoints();
            if (!TryGetNativeGroupAxis(horizontal, layout.HorizontalOffsetPoints,
                    layout.HorizontalAlignment, pageSize.Width.ToPoints(), margins.Left.ToPoints(), margins.Right.ToPoints(), layout.WidthPoints, false, out x, anchor) ||
                !TryGetNativeGroupAxis(layout.VerticalRelativeFrom, layout.VerticalOffsetPoints,
                    layout.VerticalAlignment, pageSize.Height.ToPoints(), margins.Top.ToPoints(), margins.Bottom.ToPoints(), layout.HeightPoints, true, out y)) return false;
            verticalMargins = CreateNativeVerticalMarginAnchor(layout.VerticalRelativeFrom, layout.VerticalOffsetPoints.HasValue ? null : layout.VerticalAlignment, margins);
            // A group may run past the page edge, as a full-bleed band often does; the page box clips it.
            return x < pageSize.Width.ToPoints() && x + layout.WidthPoints > 0D &&
                (paragraphRelative || y < pageSize.Height.ToPoints() && y + layout.HeightPoints > 0D);
        }

        private static bool TryReadNativeRunningGroupExclusion(OfficeXmlNode drawing, WordDrawingLayoutInfo layout,
            out PdfCore.PdfImageTextExclusion? exclusion) {
            exclusion = null;
            if (layout.WrapKind == WordDrawingWrapKind.None) return true;
            OfficeXmlNode anchor = drawing.Child(Wp, "anchor");
            if (anchor.IsNone || !TryReadNativePlacedTextBoxExclusion(anchor, out exclusion)) return false;
            if (exclusion != null) exclusion = AddNativeEffectExtentToExclusion(anchor, exclusion);
            return true;
        }

        /// <summary>
        /// Places a drawing on one axis from its distance or its alignment. Word aligns across the page with the room it
        /// records beside the drawing for effects such as a shadow, which <paramref name="anchor"/> supplies.
        /// </summary>
        private static bool TryGetNativeGroupAxis(string? reference, double? offset, string? alignment,
            double pageLength, double leadingMargin, double trailingMargin, double length, bool vertical, out double position,
            OfficeXmlNode anchor = default) {
            position = 0D;
            bool paragraph = vertical && reference == "paragraph";
            // A position can also be measured in one of the page's margin strips.
            bool leadingStrip = reference == (vertical ? "topMargin" : "leftMargin");
            bool trailingStrip = reference == (vertical ? "bottomMargin" : "rightMargin");
            if (reference != "page" && reference != "margin" && !paragraph && !leadingStrip && !trailingStrip) return false;
            double origin = reference == "margin" ? leadingMargin : trailingStrip ? pageLength - trailingMargin : 0D;
            double available = reference == "margin" ? pageLength - leadingMargin - trailingMargin
                : leadingStrip ? leadingMargin : trailingStrip ? trailingMargin : pageLength;
            if (offset.HasValue) { position = origin + offset.Value; return true; }
            if (paragraph) return false;
            double Extent(string side) => anchor.IsNone ? 0D : Math.Max(0L, anchor.Child(Wp, "effectExtent").Int64Attr(side) ?? 0L) / NativeEmusPerPoint;
            double leading = Extent("l");
            length += leading + Extent("r");
            position = origin + leading + (alignment == "center" ? (available - length) / 2D
                : alignment == "right" || alignment == "bottom" ? available - length : 0D);
            return alignment is "left" or "right" or "top" or "bottom" or "center";
        }

        /// <summary>
        /// Whether <see cref="ProjectNativeParagraphShapeGroups"/> finds the place of a floating body drawing, which it then
        /// paints there.
        /// </summary>
        private static bool CanPlaceNativeBodyDrawing(WordParagraph paragraph, WordSection section, OfficeXmlNode drawing,
            WordDrawingLayoutInfo layout, WordPdfExportOptions? options) {
            global::OfficeIMO.OfficePageSize pageSize = GetNativePageSize(section, options);
            if (layout.BehindDocument && layout.WrapKind == WordDrawingWrapKind.None)
                return TryGetNativeGroupPosition(pageSize, paragraph, layout, options, out _, out _, out _, out _, out _, drawing);
            return TryResolveNativeAnchoredImageGeometry(paragraph._document, drawing, layout, section, pageSize,
                    GetNativeMargins(section, options, (0D, 0D)), layout.WidthPoints, layout.HeightPoints, out _) &&
                TryReadNativeAnchoredImageExclusion(drawing.Child(Wp, "anchor"), out _, out _);
        }

        /// <summary>Places a body group in front of the text, or keeps the text out of it as its wrapping asks.</summary>
        private static bool TryAddNativeBodyShapeGroup(global::OfficeIMO.OfficePageSize pageSize, WordParagraph paragraph, OfficeXmlNode drawing,
            WordDrawingLayoutInfo layout, NativeGroupScene? scene, WordPdfExportOptions? options, PdfCore.PdfParagraphStyle style, ref int imageCount,
            WordSection? anchorSection) {
            OfficeXmlNode anchor = drawing.Child(Wp, "anchor");
            if ((paragraph.GetBodySection() ?? anchorSection) is not { } section || anchor.IsNone || drawing.Ancestor(W, "txbxContent").Exists) return false;
            bool wraps = layout.WrapKind != WordDrawingWrapKind.None;
            global::OfficeIMO.OfficeInsets margins = wraps ? GetNativeMargins(section, options, (0D, 0D)) : GetNativeMargins(section, options);
            double width = layout.WidthPoints, height = layout.HeightPoints;
            if (!TryResolveNativeAnchoredImageGeometry(paragraph._document, drawing, layout, section, pageSize, margins, width, height,
                    out NativeAnchoredImagePlacement placement) ||
                !TryReadNativeAnchoredImageExclusion(anchor, out PdfCore.PdfImageTextExclusion? exclusion, out _)) return false;
            // The group paints in its own coordinates, from its top-left corner.
            var content = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            if (scene != null) {
                scene.Paint(content);
            } else {
                OfficeXmlNode fallback = GetNativeGroupVmlFallback(drawing);
                if (fallback.IsNone) return false;
                CountNativeVmlGroupImages(fallback, options, ref imageCount);
                if (!RenderNativeGroupVmlFallback(content, paragraph._document, fallback, 0D, 0D, width, height, pageSize, options)) return false;
                WarnNativeGroup(options, "native-shape-group-vml-fallback", "The shape group was rendered through its VML fallback because its DrawingML geometry or transforms are unsupported.");
            }
            if (exclusion == null) {
                var placed = new PdfCore.PdfPageCanvas();
                placed.Effect(OfficeTransform.Translate(placement.X, placement.Y), 1D, target => target.AddItems(content.Items));
                AddNativeGroupCanvas(style, placed, placement.ParagraphY, layout.RelativeHeight, placement.MarginX ? margins.Left.ToPoints() : null,
                    inFrontOfText: true, placement.FirstLineY, placement.LineCharacter, placement.FollowsLine, placement.VerticalMargins, placement.Column);
                return true;
            }
            if (exclusion.Polygon == null) exclusion = AddNativeEffectExtentToExclusion(anchor, exclusion);
            IReadOnlyList<PdfCore.PdfCanvasItem> paint = new PdfCore.PdfCanvasItem[] { layout.BehindDocument
                ? new PdfCore.PdfCanvasBehindTextItem(content.Items, layout.RelativeHeight)
                : new PdfCore.PdfCanvasInFrontOfTextItem(content.Items, layout.RelativeHeight) };
            var combined = new PdfCore.PdfPageCanvas();
            if (style.AnchoredCanvas != null) combined.AddItems(style.AnchoredCanvas.Items);
            combined.AddItems(new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasAnchoredImageItem(drawing, new PdfCore.PdfCanvasBlock(paint), width, height,
                placement.ToPosition(margins.Left.ToPoints()), exclusion) });
            style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(combined.Items);
            return true;
        }

        /// <summary>A text box without text, fields or drawings shows only its shape. A field can show a page number although the file stores none.</summary>
        private static bool HasNativeGroupText(OfficeXmlNode textBox) =>
            HasNativeGroupTextField(textBox) || textBox.DescendantElements().Any(node => (node.IsW("t") || node.IsW("delText") && ShowsNativeRevisionMarkup) && !string.IsNullOrWhiteSpace(node.InnerText) || node.IsW("drawing") || node.IsW("pict") ||
                node.IsW("object") || node.IsW("tbl") || node.IsW("sym") || node.IsW("numPr") || node.LocalName == "oMath");

        private static bool TryAddNativeGroupPicture(OfficeDrawing scene, OfficeXmlNode picture, double x, double y, double width, double height,
            bool placed, double rotation, bool flipHorizontal, bool flipVertical, WordPdfExportOptions? options) {
            OfficeXmlNode fill = picture.Child(WordXml.Pic, "blipFill");
            if (!TryReadNativePictureFill(fill, options, out byte[] bytes, out OfficeImageSourceCrop crop)) return false;
            var projection = new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, width, height), crop,
                flipHorizontal: flipHorizontal, flipVertical: flipVertical);
            if (!placed) {
                scene.AddImage(bytes, null, projection.Translate(x, y));
                return true;
            }
            var turned = new OfficeDrawing(width, height);
            turned.AddImage(bytes, null, projection);
            scene.AddEffectDrawing(turned, OfficeTransform.RotateDegrees(rotation, width / 2D, height / 2D).Then(OfficeTransform.Translate(x, y)));
            return true;
        }

        /// <summary>Reads the picture of a <c>blipFill</c> and the part of it that shows.</summary>
        private static bool TryReadNativePictureFill(OfficeXmlNode fill, WordPdfExportOptions? options, out byte[] bytes, out OfficeImageSourceCrop crop) {
            bytes = Array.Empty<byte>();
            crop = default;
            OfficeXmlNode blip = fill.Child(A, "blip");
            // The group's stored copy may already show an effect that cannot be drawn here.
            if (blip.IsNone || ReadNativePictureEffects(blip, default)?.Unsupported.Count > 0) return false;
            CancellationToken cancellation = options?.CancellationToken ?? default;
            if (!fill.TryGetRelatedImagePartBytes(blip.Attribute(WordXml.R, "embed"), NativeVmlImageMaxBytes, out byte[]? source) || source == null ||
                !TryPrepareNativePdfImageBytes(source, out bytes, out _, cancellation)) return false;
            bytes = ApplyNativePictureEffects(bytes, blip, default, options, "picture fill", cancellation);
            OfficeXmlNode part = fill.Child(A, "srcRect");
            double left = ReadNativeRelativeEdge(part, "l"), top = ReadNativeRelativeEdge(part, "t"),
                right = ReadNativeRelativeEdge(part, "r"), bottom = ReadNativeRelativeEdge(part, "b");
            if (left < 0D || top < 0D || right < 0D || bottom < 0D || left + right >= 1D || top + bottom >= 1D) return false;
            crop = new OfficeImageSourceCrop(left, top, right, bottom);
            return true;
        }

        private static double ReadNativeRelativeEdge(OfficeXmlNode rectangle, string name) => (rectangle.Int32Attr(name) ?? 0) / 100000D;

        /// <summary>
        /// The drawing of a shape that a stretched picture fills: the picture inside the shape's outline, then the outline.
        /// Null for a shape with any other fill. The picture counts against the paragraph's limit.
        /// </summary>
        private static OfficeDrawing? CreateNativePictureFilledShape(WordShape shape, OfficeShape outline, WordPdfExportOptions? options, ref int imageCount) =>
            PrepareNativePictureFilledShape(shape, outline, options, ref imageCount)?.Invoke(outline);

        /// <summary>Reads the picture that fills a shape once and returns what draws it inside the outline, which may have another size by then.</summary>
        private static Func<OfficeShape, OfficeDrawing>? PrepareNativePictureFilledShape(WordShape shape, OfficeShape outline, WordPdfExportOptions? options, ref int imageCount) {
            OfficeXmlNode properties = GetNativeWpsShapeProperties(shape.WpsShapeNode());
            OfficeXmlNode fill = properties.IsNone ? default : properties.Child(A, "blipFill");
            OfficeXmlNode stretch = fill.IsNone ? default : fill.Child(A, "stretch");
            if (stretch.IsNone || outline.Width <= 0D || outline.Height <= 0D ||
                outline.Kind is not (OfficeShapeKind.Rectangle or OfficeShapeKind.RoundedRectangle or OfficeShapeKind.Path)) return null;
            if (++imageCount > (options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph)) throw ImageLimit(options);
            if (!TryReadNativePictureFill(fill, options, out byte[] bytes, out OfficeImageSourceCrop crop)) {
                if (options != null) AddNativeExportWarning(options, "native-shape-picture-fill-unsupported", "shape fill",
                    "The picture that fills a shape was left out because the PDF engine cannot prepare it.");
                return null;
            }
            // The picture can end inside the shape or reach past it.
            OfficeXmlNode target = stretch.Child(A, "fillRect");
            double left = ReadNativeRelativeEdge(target, "l"), top = ReadNativeRelativeEdge(target, "t");
            double width = 1D - left - ReadNativeRelativeEdge(target, "r"), height = 1D - top - ReadNativeRelativeEdge(target, "b");
            if (width <= 0D || height <= 0D) return null;
            OfficeXmlNode transform = properties.Child(A, "xfrm");
            bool flipHorizontal = ParseBoolean(transform.Attr("flipH")) == true, flipVertical = ParseBoolean(transform.Attr("flipV")) == true;
            return frame => {
                var scene = new OfficeDrawing(frame.Width, frame.Height);
                // The shadow lies behind the picture. A shape with neither fill nor outline paints only its shadow.
                OfficeShape shadow = frame.Clone();
                shadow.FillColor = shadow.StrokeColor = null;
                ApplyNativeDrawingShadow(shadow, properties, GetNativeDrawingThemeColors(GetNativeShapeSourcePart(shape)));
                frame.Shadow = null;
                if (shadow.Shadow != null) scene.AddShape(shadow, 0D, 0D);
                OfficeClipPath clip = frame.Kind switch {
                    OfficeShapeKind.RoundedRectangle => OfficeClipPath.RoundedRectangle(frame.Width, frame.Height, frame.CornerRadius),
                    OfficeShapeKind.Path => OfficeClipPath.Path(frame.Width, frame.Height, frame.PathCommands),
                    _ => OfficeClipPath.Rectangle(frame.Width, frame.Height)
                };
                scene.AddImage(bytes, null, new OfficeImageProjection(new OfficeImagePlacement(left * frame.Width, top * frame.Height, width * frame.Width, height * frame.Height),
                    crop, flipHorizontal: flipHorizontal, flipVertical: flipVertical), new OfficeDrawingImageOptions { ClipPath = clip });
                return scene.AddShape(frame, 0D, 0D);
            };
        }

        /// <summary>Draws a group from its own markup and counts its pictures against the paragraph's limit.</summary>
        private static bool TryAddNativeGroup(NativeGroupScene scene, OfficeXmlNode group, WordParagraph run, OfficeXmlNode drawing,
            WordPdfExportOptions? options, ref int imageCount) {
            int pictures = imageCount;
            if (!TryAddNativeGroupChildren(scene, group, 0D, 0D, scene.Width, scene.Height, run, drawing,
                    GetNativeDrawingThemeColors(drawing), options, 0, ref pictures)) return false;
            imageCount = pictures;
            return true;
        }

        /// <summary>Draws what can be drawn of a group that <see cref="TryAddNativeGroup"/> cannot draw as a whole, and reports the rest.</summary>
        private static bool TryAddNativePartialGroup(ref NativeGroupScene scene, OfficeXmlNode group, WordParagraph run, OfficeXmlNode drawing,
            WordPdfExportOptions? options, ref int imageCount) {
            NativeGroupScene partial = scene.WithoutUnsupported();
            if (!TryAddNativeGroup(partial, group, run, drawing, options, ref imageCount)) return false;
            scene = partial;
            WarnNativeGroup(options, "native-shape-group-unsupported", "Parts of a shape group or canvas have unsupported geometry, text or content and were left out.");
            return true;
        }

        // A chart is laid out for the size the group gives it, and one outside the sizes of the chart renderer is scaled evenly.
        private static void AddNativeGroupChart(OfficeDrawing scene, OfficeXmlNode frame, WordParagraph run,
            double x, double y, double width, double height, WordPdfExportOptions? options) {
            double scale = Math.Max(1D, Math.Max(MinNativeWordChartWidthPoints / width, MinNativeWordChartHeightPoints / height));
            scale = Math.Min(scale, MaxNativeWordChartWidthPoints / Math.Max(width, height));
            var size = (width * scale, height * scale);
            WordChart chart;
            try {
                chart = new WordChart(run._document, run, frame);
            } catch (Exception exception) when (exception is System.Xml.XmlException or OfficeInvalidFileException) {
                WarnNativeGroup(options, "unsupported-chart", "A chart in a shape group or canvas is damaged and was left out: " + exception.Message);
                return;
            }
            if (PrepareNativeChart(chart, options, "shape group chart", size) is not { Width: > 0D, Height: > 0D } drawing) return;
            scene.AddEffectDrawing(drawing, OfficeTransform.Scale(width / drawing.Width, height / drawing.Height).Then(OfficeTransform.Translate(x, y)));
        }

        private const double MaximumNativeGroupOverhang = 0.5D;

        private static bool TryAddNativeGroupChildren(NativeGroupScene scene, OfficeXmlNode group,
            double left, double top, double width, double height, WordParagraph run, OfficeXmlNode drawing,
            IReadOnlyDictionary<string, OfficeColor> theme, WordPdfExportOptions? options, int depth, ref int imageCount) {
            if (depth >= 32) throw new InvalidDataException("Word shape group nesting exceeds the PDF export limit of 32 levels.");
            // The content of a canvas is placed in the canvas's own size.
            bool canvas = group.Is(WordXml.Wpc, "wpc");
            double cx = 0D, cy = 0D, cw = width * NativeEmusPerPoint, ch = height * NativeEmusPerPoint;
            if (!canvas) {
                OfficeXmlNode groupProperties = group.Elements().FirstOrDefault(child => child.LocalName == "grpSpPr");
                OfficeXmlNode transform = groupProperties.IsNone ? default : groupProperties.Child(A, "xfrm");
                OfficeXmlNode childExtents = transform.IsNone ? default : transform.Child(A, "chExt");
                OfficeXmlNode childOffset = transform.IsNone ? default : transform.Child(A, "chOff");
                if (transform.IsNone || transform.Int32Attr("rot") is > 0 or < 0 || ParseBoolean(transform.Attr("flipH")) == true || ParseBoolean(transform.Attr("flipV")) == true ||
                    childExtents.Int64Attr("cx") is not long childWidth || childWidth <= 0 || childExtents.Int64Attr("cy") is not long childHeight || childHeight <= 0) return false;
                (cw, ch) = (childWidth, childHeight);
                cx = childOffset.Int64Attr("x") ?? 0L;
                cy = childOffset.Int64Attr("y") ?? 0L;
            }
            bool visible = false;
            if (canvas) {
                OfficeShape area = OfficeShape.Rectangle(width, height);
                ApplyNativeShapeStyle(area, WordConverterNodes.CreateGroupChildShape(run, drawing, CreateNativeCanvasFrame(group)), theme);
                scene.Drawing.AddShape(area, left, top);
                visible = true;
            }
            foreach (OfficeXmlNode child in group.SelectedChildren()) {
                options?.CancellationToken.ThrowIfCancellationRequested();
                if (child.LocalName is "cNvPr" or "cNvGrpSpPr" or "grpSpPr" or "extLst" or "bg" or "whole") continue;
                if (TryAddNativeGroupChild(child, ref imageCount)) visible = true;
                else if (!scene.LeaveOut()) return false;
            }
            return visible;

            bool TryAddNativeGroupChild(OfficeXmlNode child, ref int imageCount) {
                bool nested = child.Is(WordXml.Wpg, "grpSp") || child.Is(WordXml.Wpg, "wgp");
                bool picture = child.Is(WordXml.Pic, "pic");
                bool chart = (child.Is(WordXml.Wpg, "graphicFrame") || child.Is(WordXml.Wpc, "graphicFrame")) && WordChart.IsChartFrame(child);
                if (!nested && !picture && !chart && !child.Is(Wps, "wsp")) return false;
                OfficeXmlNode properties = child.Elements().FirstOrDefault(item => item.LocalName == (nested ? "grpSpPr" : "spPr"));
                OfficeXmlNode childTransform = chart ? child.Elements().FirstOrDefault(item => item.LocalName == "xfrm") : properties.IsNone ? default : properties.Elements().FirstOrDefault(item => item.LocalName == "xfrm");
                OfficeXmlNode offset = childTransform.IsNone ? default : childTransform.Child(A, "off");
                OfficeXmlNode extent = childTransform.IsNone ? default : childTransform.Child(A, "ext");
                if (extent.Int64Attr("cx") is not long ew || extent.Int64Attr("cy") is not long eh || ew < 0 || eh < 0 || ew == 0 && eh == 0) return false;
                double x = left + ((offset.Int64Attr("x") ?? 0L) - cx) * width / cw;
                double y = top + ((offset.Int64Attr("y") ?? 0L) - cy) * height / ch;
                double w = Math.Max(0.01D, ew * width / cw), h = Math.Max(0.01D, eh * height / ch);
                double rotation = nested || chart ? 0D : (childTransform.Int32Attr("rot") ?? 0) / 60000D;
                OfficeTransform turn = OfficeTransform.RotateDegrees(rotation, w / 2D, h / 2D);
                // Rounded child coordinates, or a hairline drawn a little thicker than its group, can pass the frame by a fraction of a point.
                // Word shows all of a child that passes it further.
                bool overhangs = x < -MaximumNativeGroupOverhang || y < -MaximumNativeGroupOverhang ||
                    x + w > scene.Width + MaximumNativeGroupOverhang || y + h > scene.Height + MaximumNativeGroupOverhang;
                bool placed = overhangs || rotation != 0D;
                if (!placed) {
                    x = Math.Max(0D, Math.Min(x, scene.Width - w));
                    y = Math.Max(0D, Math.Min(y, scene.Height - h));
                    w = Math.Min(w, scene.Width - x);
                    h = Math.Min(h, scene.Height - y);
                }
                if (nested) {
                    if (!TryAddNativeGroupChildren(scene, child, x, y, w, h, run, drawing, theme, options, depth + 1, ref imageCount)) return false;
                } else if (chart) {
                    AddNativeGroupChart(scene.Drawing, child, run, x, y, w, h, options);
                } else {
                    bool flipH = ParseBoolean(childTransform.Attr("flipH")) == true, flipV = ParseBoolean(childTransform.Attr("flipV")) == true;
                    if (picture) {
                        if (++imageCount > (options?.MaxImagesPerParagraph ?? WordPdfExportOptions.DefaultMaxImagesPerParagraph)) throw ImageLimit(options);
                        if (!TryAddNativeGroupPicture(scene.Drawing, child, x, y, w, h, placed, rotation, flipH, flipV, options)) return false;
                        return true;
                    }
                    string? preset = properties.IsNone ? null : properties.Child(A, "prstGeom").Attr("prst");
                    OfficeShape? shape = preset == null ? CreateNativeCustomGeometryShape(properties, w, h, flipH, flipV)
                        : CreateNativeDrawingPresetShape(preset, w, h, flipH, flipV, GetNativePresetAdjustments(properties));
                    if (shape == null) return false;
                    // Paths painted differently from each other stay with the drawing's fallback.
                    if (preset == null && (OmitsNativeCustomPathPaint(properties, fill: true) == null || OmitsNativeCustomPathPaint(properties, fill: false) == null)) return false;
                    WordShape wordShape = WordConverterNodes.CreateGroupChildShape(run, drawing, child);
                    ApplyNativeShapeStyle(shape, wordShape, theme);
                    if (properties.Exists && properties.Child(A, "blipFill").Exists) {
                        if (CreateNativePictureFilledShape(wordShape, shape, options, ref imageCount) is not { } filled) return false;
                        scene.Drawing.AddEffectDrawing(filled, turn.Then(OfficeTransform.Translate(x, y)));
                    } else if (!placed) scene.Drawing.AddShape(shape, x, y);
                    else scene.Drawing.AddEffectDrawing(new OfficeDrawing(Math.Max(1D, w), Math.Max(1D, h)).AddShape(shape, 0D, 0D), turn.Then(OfficeTransform.Translate(x, y)));
                    if (child.FirstDescendantSkippingExtLst(Wps, "txbx") is { Exists: true } text && HasNativeGroupText(text) &&
                        (flipH || flipV || !scene.TryAddText(run._document, child, text.WChild("txbxContent"), x, y, w, h,
                            GetNativePlacedTextBoxOutlineInset(shape), rotation))) return scene.LeaveOut();
                }
                return true;
            }
        }
    }
}
