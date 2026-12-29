using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private const double MinimumNativeShapeSceneExtent = 0.75D;

        // The width of an outline that gives none, in DrawingML and in VML.
        private const double DefaultNativeOutlineWidth = 0.75D;

        private static bool RenderNativeShape(INativePdfFlow pdf, WordShape shape, WordPdfExportOptions? options, ref int imageCount, double spacingAfter = 6D, NativeObjectParagraphSpacing? paragraphSpacing = null) {
            if (shape == null) {
                return false;
            }
            // An older shape hangs from the top of its line, and with a locked anchor stands at its foot as a letter does.
            bool alignToLineTop = shape.DrawingNode().IsNone && !shape.VmlShapeNode.Elements().Any(node => node.LocalName == "anchorlock") ||
                (shape.TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout) && layout.Placement == WordDrawingPlacementKind.Anchored);
            // Hidden flow shapes retain their occupied line height while omitting paint.
            if (shape.Hidden == true && GetNativeShapeDimensions(shape) is { Height: > 0D } dimensions) {
                RenderNativeFlowObject(pdf, paragraphSpacing,
                    flow => flow.Spacer(dimensions.Height + spacingAfter), alignToLineTop);
                return true;
            }
            if (paragraphSpacing != null && shape.Hidden != true && CreateNativeHorizontalLineStyle(shape) is { } horizontalLine) {
                RenderNativeFlowObject(pdf, paragraphSpacing, flow => {
                    flow.HR(style: horizontalLine);
                    flow.Spacer(NativeHorizontalLineRoom);
                });
                return true;
            }
            OfficeShape? nativeShape = CreateNativeShape(shape);
            if (nativeShape == null) {
                return false;
            }

            if ((nativeShape.Width > 0D || nativeShape.Height > 0D) &&
                !double.IsInfinity(nativeShape.Width) && !double.IsInfinity(nativeShape.Height)) {
                // A flow shape wider than its column is scaled to the column, as a drawing scene, instead of failing layout.
                // A straight line has no extent across it, so its scene keeps a minimal one.
                OfficeDrawing scene = CreateNativePictureFilledShape(shape, nativeShape, options, ref imageCount) ?? new OfficeDrawing(Math.Max(nativeShape.Width, MinimumNativeShapeSceneExtent),
                    Math.Max(nativeShape.Height, MinimumNativeShapeSceneExtent)).AddShape(nativeShape, 0D, 0D);
                scene = TurnNativeInlineShape(scene, shape);
                // The room of its effects belongs to a shape's line, except for a flat line, which is no taller than the paragraph mark.
                OfficeXmlNode inline = nativeShape.Height > 0D ? shape.DrawingNode().Child(WordXml.Wp, "inline") : default;
                double above = GetNativeInlineEffectExtent(inline, "t"), below = GetNativeInlineEffectExtent(inline, "b");
                RenderNativeFlowObject(pdf, paragraphSpacing, flow => {
                    if (above > 0D) flow.Spacer(above);
                    flow.Drawing(scene, global::OfficeIMO.OfficeAlignment.Left, spacingAfter: spacingAfter,
                        style: new PdfCore.PdfDrawingStyle { ConstrainToContentWidth = true, ConstrainToContentHeight = true });
                    if (below > 0D) flow.Spacer(below);
                }, alignToLineTop);
                return true;
            }

            RenderNativeFlowObject(pdf, paragraphSpacing,
                flow => flow.Shape(nativeShape, global::OfficeIMO.OfficeAlignment.Left, spacingAfter: spacingAfter), alignToLineTop);
            return true;
        }

        // Word keeps this room above and below a horizontal line, also when the line of text around it is no taller.
        private const double NativeHorizontalLineRoom = 2.5D;

        // The largest size that Word stores for a drawing, 22 inches.
        private const double MaximumNativeHorizontalLineHeight = 1584D;

        /// <summary>
        /// The rule of a horizontal line, which Word stores as a rectangle and draws across the text whatever width that gives.
        /// Null for other shapes and for a line that takes only a part of the text's width.
        /// </summary>
        private static PdfCore.PdfHorizontalRuleStyle? CreateNativeHorizontalLineStyle(WordShape shape) {
            const string office = "urn:schemas-microsoft-com:office:office";
            OfficeXmlNode vml = shape.VmlShapeNode;
            if (vml.IsNone || ParseNativeVmlBoolean(vml.Attr(office, "hr")) != true) return null;
            if (double.TryParse(vml.Attr(office, "hrpct"), NumberStyles.Float, CultureInfo.InvariantCulture, out double share) && share is > 0D and < 1000D) return null;
            double height = ParseNativeVmlStyle(vml.Attr("style")).TryGetValue("height", out string? value) ? ResolveNativeVmlLength(value, 1D, 1D) ?? 0D : 0D;
            if (height > MaximumNativeHorizontalLineHeight) return null;
            // The thinnest line shows only the two gray strokes of its raised edge, unless it has none.
            bool edgeOnly = height < 0.48D && ParseNativeVmlBoolean(vml.Attr(office, "hrnoshade")) != true;
            return new PdfCore.PdfHorizontalRuleStyle {
                Thickness = OfficeLength.Points(Math.Max(0.48D, height)),
                Color = (edgeOnly ? null : ParseNativeColor(shape.FillColorValue)) ?? OfficeColor.FromRgb(160, 160, 160),
                LeadingOffset = NativeHorizontalLineRoom, SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero
            };
        }

        /// <summary>
        /// Draws a floating shape at its anchor position, behind or in front of the text, as Word does, instead of
        /// placing it in the flow where it would push the following content down.
        /// </summary>
        private static bool TryAddNativeAnchoredShape(INativePdfFlow pdf, WordShape shape, PdfCore.PdfParagraphStyle style,
            WordSection? section, WordPdfExportOptions? options, ref int imageCount) {
            OfficeXmlNode drawing = shape.DrawingNode() is { IsNone: false } modern ? modern : shape.VmlShapeNode;
            if (shape.Hidden == true && IsNativeFloatingVmlShape(drawing)) {
                // A hidden shape keeps no room, and its paragraph keeps the line that anchors it.
                style.AnchoredCanvas ??= new PdfCore.PdfCanvasBlock(Array.Empty<PdfCore.PdfCanvasItem>());
                return true;
            }
            if (!TryPrepareNativeAnchoredShape(shape, section, options, pdf.PageSize, out OfficeShape? nativeShape,
                    out WordDrawingLayoutInfo layout, out global::OfficeIMO.OfficeInsets margins,
                    out NativeAnchoredImagePlacement placement, out PdfCore.PdfImageTextExclusion? exclusion,
                    out (double Width, double Height) size)) return false;

            OfficeDrawing? filled = CreateNativePictureFilledShape(shape, nativeShape!, options, ref imageCount);
            void Paint(PdfCore.PdfPageCanvas target) {
                if (filled == null) target.Shape(nativeShape!, OfficeLength.Zero, OfficeLength.Zero);
                else target.Drawing(filled, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(filled.Width), OfficeLength.Points(filled.Height));
            }
            var canvas = new PdfCore.PdfPageCanvas();
            double rotation = GetNativeDrawingRotation(GetNativeWpsShapeProperties(shape.WpsShapeNode()));
            if (exclusion != null) {
                // The shared picture route places the shape once and keeps the text out of its room.
                canvas.Effect(CreateNativeDrawingPlacement(0D, 0D, size.Width, size.Height, rotation), 1D, Paint);
                var item = CreateNativeTurnedAnchorItem(drawing, canvas.Items,
                    // The text keeps its distance from a line itself, which has no extent across it; an item needs one above zero.
                    Math.Max(size.Width, 0.001D), Math.Max(size.Height, 0.001D),
                    new PdfCore.PdfAnchoredImagePosition(placement.X, placement.Y, placement.MarginX, placement.MarginX ? margins.Left.ToPoints() : 0D, placement.ParagraphY, placement.FirstLineY, placement.FollowsLine, placement.VerticalMargins),
                    exclusion, rotation, items => IsNativeBehindText(layout)
                        ? new PdfCore.PdfCanvasBehindTextItem(items, layout.RelativeHeight) : new PdfCore.PdfCanvasInFrontOfTextItem(items, layout.RelativeHeight));
                style.AnchoredCanvas = new PdfCore.PdfCanvasBlock((style.AnchoredCanvas?.Items ?? Array.Empty<PdfCore.PdfCanvasItem>()).Append(item).ToArray());
                return true;
            }
            // An anchor may sit above or left of its origin or reach past the page edge, so the offset is a transform.
            var content = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            Paint(content);
            canvas.Effect(CreateNativeDrawingPlacement(placement.X, placement.Y, size.Width, size.Height, rotation), 1D,
                nested => nested.AddItems(content.Items));
            AddNativeGroupCanvas(style, canvas, placement.ParagraphY, layout.RelativeHeight,
                placement.MarginX ? margins.Left.ToPoints() : null, inFrontOfText: !IsNativeBehindText(layout), fromFirstLine: placement.FirstLineY, lineCharacter: placement.LineCharacter, followsLine: placement.FollowsLine, verticalMargins: placement.VerticalMargins);
            return true;
        }

        /// <summary>Builds a floating shape and resolves its position, and the room it keeps free of text, without painting it.</summary>
        private static bool TryPrepareNativeAnchoredShape(WordShape shape, WordSection? section, WordPdfExportOptions? options,
            global::OfficeIMO.OfficePageSize pageSize, out OfficeShape? nativeShape, out WordDrawingLayoutInfo layout,
            out global::OfficeIMO.OfficeInsets margins, out NativeAnchoredImagePlacement placement,
            out PdfCore.PdfImageTextExclusion? exclusion, out (double Width, double Height) size, bool storedMargins = false) {
            size = default;
            nativeShape = null;
            layout = null!;
            placement = default;
            exclusion = null;
            margins = section == null
                ? global::OfficeIMO.OfficeInsets.Uniform(global::OfficeIMO.OfficeLength.Points(0D))
                // Deciding how a header or footer is laid out cannot wait for the margins that layout expands.
                : storedMargins ? GetNativeMargins(section, options, (0D, 0D)) : GetNativeMargins(section, options);
            OfficeXmlNode drawing = shape.DrawingNode();
            bool legacy = drawing.IsNone && IsNativeFloatingVmlShape(shape.VmlShapeNode);
            if (legacy) drawing = shape.VmlShapeNode;
            if (!legacy && drawing.Child(Wp, "anchor").IsNone || shape.Hidden == true ||
                !TryReadNativeDrawingLayout(shape._document, drawing, out layout) ||
                GetNativeShapeDimensions(shape) is not { } stored) return false;
            size = legacy ? stored : ResolveNativeRelativeShapeSize(drawing.Child(Wp, "anchor"), stored, pageSize, margins);
            if (!(legacy ? TryReadNativeVmlTextBoxExclusion(drawing, ParseNativeVmlStyle(drawing.Attr("style")), out exclusion)
                    : TryReadNativeShapeExclusion(drawing, layout, (Math.Max(layout.WidthPoints, size.Width), Math.Max(layout.HeightPoints, size.Height)), out exclusion))) return false;
            nativeShape = CreateNativeShape(shape, size);
            return nativeShape != null && TryResolveNativeAnchoredImageGeometry(shape._document, drawing, layout, section, pageSize,
                margins, size.Width, size.Height, out placement);
        }

        /// <summary>
        /// Reads the room that an anchored shape keeps free of text, which is null when it leaves the text alone. Besides a
        /// shape without wrapping, that is a straight line whose frame has no area with its text distances and effect extents.
        /// </summary>
        private static bool TryReadNativeShapeExclusion(OfficeXmlNode drawing, WordDrawingLayoutInfo layout, (double Width, double Height) size,
            out PdfCore.PdfImageTextExclusion? exclusion) {
            exclusion = null;
            if (layout.WrapKind == WordDrawingWrapKind.None) return true;
            OfficeXmlNode anchor = drawing.Child(Wp, "anchor");
            if (!TryReadNativeAnchoredImageExclusion(anchor, out exclusion, out _) || exclusion == null) return false;
            // A wrap polygon already encloses the shape's effects.
            if (exclusion.Polygon == null) exclusion = AddNativeEffectExtentToExclusion(anchor, exclusion);
            if (!(size.Width + exclusion.DistanceLeft + exclusion.DistanceRight > 0D) ||
                !(size.Height + exclusion.DistanceTop + exclusion.DistanceBottom > 0D)) exclusion = null;
            return true;
        }

        /// <summary>
        /// Whether a shape's text path is drawn. An explicit <c>on</c> wins; without one the shape takes it from its
        /// shape type, and Word's text preset (<c>_x0000_t136</c>, <c>o:spt="136"</c>) turns it on. VML's default is off.
        /// </summary>
        private static bool IsNativeVmlTextPathOn(OfficeXmlNode shape, OfficeXmlNode textPath) {
            if (ParseNativeVmlBoolean(textPath.Attr("on")) is bool on) return on;
            string? typeId = shape.Attr("type")?.TrimStart('#');
            if (string.IsNullOrEmpty(typeId)) return false;
            OfficeXmlNode root = shape;
            while (!root.Parent.IsNone) root = root.Parent;
            foreach (OfficeXmlNode shapeType in root.Descendants(V, "shapetype")) {
                if (!string.Equals(shapeType.Attr("id"), typeId, StringComparison.Ordinal)) continue;
                if (ParseNativeVmlBoolean(shapeType.Child(V, "textpath").Attr("on")) is bool typeOn) return typeOn;
                if (shapeType.Attr("urn:schemas-microsoft-com:office:office", "spt") == "136") return true;
                break;
            }
            return typeId == "_x0000_t136";
        }

        private static bool? ParseNativeVmlBoolean(string? value) => value switch {
            "t" => true,
            "f" => false,
            _ => WordXml.ParseBoolean(value)
        };

        /// <summary>Applies the size that a floating shape takes as a share of the page or of the room between its margins.</summary>
        private static (double Width, double Height) ResolveNativeRelativeShapeSize(OfficeXmlNode anchor, (double Width, double Height) size,
            global::OfficeIMO.OfficePageSize pageSize, global::OfficeIMO.OfficeInsets margins) {
            OfficeXmlNode relativeWidth = anchor.Child(Wp14, "sizeRelH"), relativeHeight = anchor.Child(Wp14, "sizeRelV");
            double width = size.Width, height = size.Height;
            if (!relativeWidth.IsNone && !TryGetNativeRunningRelativeExtent(ChildTextOrNull(relativeWidth, "pctWidth"), relativeWidth.Attr("relativeFrom"),
                    pageSize.Width.ToPoints(), margins.Left.ToPoints(), margins.Right.ToPoints(), ref width)) width = size.Width;
            if (!relativeHeight.IsNone && !TryGetNativeRunningRelativeExtent(ChildTextOrNull(relativeHeight, "pctHeight"), relativeHeight.Attr("relativeFrom"),
                    pageSize.Height.ToPoints(), margins.Top.ToPoints(), margins.Bottom.ToPoints(), ref height)) height = size.Height;
            return (width, height);
        }

        private static OfficeShape? CreateNativeShape(WordShape shape, (double Width, double Height)? size = null) {
            if (shape == null || shape.Hidden == true) {
                return null;
            }
            // WordArt draws its text path, not a filled frame; without text-path rendering it is left out and reported.
            // A text path that is off is not drawn, so the shape is an ordinary one.
            OfficeXmlNode textPath = shape.VmlShapeNode.Child(V, "textpath");
            if (textPath.Exists && IsNativeVmlTextPathOn(shape.VmlShapeNode, textPath)) {
                return null;
            }

            OfficeShape? nativeShape;
            OfficeXmlNode line = shape.VmlLineNode();
            OfficeXmlNode polygon = shape.VmlPolygonNode();
            if (line.Exists) {
                (double x1, double y1) = ParseNativeShapePoint(line.Attr("from") ?? "0pt,0pt");
                (double x2, double y2) = ParseNativeShapePoint(line.Attr("to") ?? "0pt,0pt");
                nativeShape = OfficeShape.Line(x1, y1, x2, y2);
            } else if (polygon.Exists && TryCreateNativePolygonShape(polygon.Attr("points"), out nativeShape)) {
            } else {
                (double Width, double Height)? dimensions = size ?? GetNativeShapeDimensions(shape);
                if (!dimensions.HasValue) {
                    return null;
                }

                double width = dimensions.Value.Width;
                double height = dimensions.Value.Height;
                if (shape.VmlOvalNode().Exists) {
                    nativeShape = OfficeShape.Ellipse(width, height);
                } else if (shape.VmlRoundRectangleNode().Exists) {
                    double arcSize = shape.ArcSize ?? 0.25D;
                    double cornerRadius = Math.Min(width, height) * Math.Max(0D, Math.Min(1D, arcSize)) / 2D;
                    nativeShape = OfficeShape.RoundedRectangle(width, height, cornerRadius);
                } else if (TryGetNativeDrawingPreset(shape, out string? presetName)) {
                    OfficeXmlNode transform = GetNativeWpsShapeProperties(shape.WpsShapeNode()).Child(A, "xfrm");
                    nativeShape = CreateNativeDrawingPresetShape(presetName, width, height,
                        ParseBoolean(transform.Attr("flipH")) == true, ParseBoolean(transform.Attr("flipV")) == true,
                        GetNativePresetAdjustments(GetNativeWpsShapeProperties(shape.WpsShapeNode())));
                    if (nativeShape == null) {
                        return null;
                    }
                } else {
                    OfficeXmlNode properties = GetNativeWpsShapeProperties(shape.WpsShapeNode());
                    OfficeXmlNode transform = properties.IsNone ? default : properties.Child(A, "xfrm");
                    nativeShape = CreateNativeCustomGeometryShape(properties, width, height,
                        ParseBoolean(transform.Attr("flipH")) == true, ParseBoolean(transform.Attr("flipV")) == true) ?? OfficeShape.Rectangle(width, height);
                }
            }

            if (nativeShape == null) {
                return null;
            }

            IReadOnlyDictionary<string, OfficeColor> themeColors = GetNativeDrawingThemeColors(GetNativeShapeSourcePart(shape));
            ApplyNativeShapeStyle(nativeShape, shape, themeColors);
            return nativeShape;
        }

        /// <summary>The root element of the part that holds the shape's run, or <see cref="OfficeXmlNode.None"/>.</summary>
        private static OfficeXmlNode GetNativeShapeSourcePart(WordShape shape) {
            OfficeXmlNode run = shape.RunNode();
            return run.IsNone ? default : run.PartRoot();
        }

        private static (double Width, double Height)? GetNativeShapeDimensions(WordShape shape) {
            double width = shape.WidthPoints;
            double height = shape.HeightPoints;
            if (width > 0 && height > 0) {
                return (width, height);
            }

            OfficeXmlNode shapeProperties = GetNativeWpsShapeProperties(shape.WpsShapeNode());
            OfficeXmlNode transform = shapeProperties.IsNone ? default : shapeProperties.Child(A, "xfrm");
            OfficeXmlNode extents = transform.IsNone ? default : transform.Child(A, "ext");

            long? cx = extents.Int64Attr("cx");
            long? cy = extents.Int64Attr("cy");
            if (!cx.HasValue || !cy.HasValue || cx.Value <= 0 || cy.Value <= 0) {
                // Without a shape transform the drawing frame's extent gives the shape its size.
                OfficeXmlNode drawing = shape.DrawingNode();
                OfficeXmlNode frame = drawing.IsNone ? default : drawing.Child(Wp, "inline");
                if (frame.IsNone && !drawing.IsNone) frame = drawing.Child(Wp, "anchor");
                OfficeXmlNode frameExtent = frame.IsNone ? default : frame.Child(Wp, "extent");
                cx = frameExtent.Int64Attr("cx");
                cy = frameExtent.Int64Attr("cy");
            }
            if (!cx.HasValue || !cy.HasValue || cx.Value < 0 || cy.Value < 0 || cx.Value == 0 && cy.Value == 0) return null;
            // Only a straight line has no extent across it.
            if ((cx.Value == 0 || cy.Value == 0) && !IsNativeDrawingLine(shape)) return null;

            return (ConvertNativeEmusToPoints(cx.Value), ConvertNativeEmusToPoints(cy.Value));
        }

        private static bool TryGetNativeDrawingPreset(WordShape shape, out string? presetName) {
            OfficeXmlNode shapeProperties = GetNativeWpsShapeProperties(shape.WpsShapeNode());
            OfficeXmlNode geometry = shapeProperties.IsNone ? default : shapeProperties.Child(A, "prstGeom");

            presetName = geometry.Attr("prst");
            return !string.IsNullOrWhiteSpace(presetName);
        }

        /// <summary>The <c>wps:spPr</c> of a <c>wps:wsp</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
        private static OfficeXmlNode GetNativeWpsShapeProperties(OfficeXmlNode wpsShape) =>
            wpsShape.IsNone ? default : wpsShape.Elements(Wps, "spPr").FirstOrDefault();

        private static OfficeShape? CreateNativeDrawingPresetShape(string? presetName, double width, double height,
            bool horizontalFlip, bool verticalFlip, Dictionary<string, long>? adjustments = null) =>
            OfficeShapePresets.TryCreate(presetName, width, height, adjustments, out OfficeShape? shape, horizontalFlip: horizontalFlip, verticalFlip: verticalFlip)
                ? shape
                : null;

        private static bool IsNativeDrawingLine(WordShape shape) =>
            TryGetNativeDrawingPreset(shape, out string? preset) && IsNativeLinePreset(preset);

        private static bool IsNativeLinePreset(string? preset) => preset?.Trim() is { } name &&
            (string.Equals(name, "line", StringComparison.OrdinalIgnoreCase) || string.Equals(name, "straightConnector1", StringComparison.OrdinalIgnoreCase));

        private static bool TryCreateNativePolygonShape(string? pointsText, out OfficeShape? shape) {
            shape = null;
            if (string.IsNullOrWhiteSpace(pointsText)) {
                return false;
            }

            string text = pointsText!;
            var points = new List<OfficePoint>();
            foreach (string token in text.Split(new[] { ' ', ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                string[] parts = token.Split(',');
                if (parts.Length != 2 ||
                    !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[0], NumberStyles.Float, CultureInfo.InvariantCulture, out double x) ||
                    !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out double y)) {
                    return false;
                }

                points.Add(new OfficePoint(x, y));
            }

            if (points.Count < 3) {
                return false;
            }

            shape = OfficeShape.Polygon(points);
            return true;
        }

        private static void ApplyNativeShapeStyle(OfficeShape nativeShape, WordShape wordShape, IReadOnlyDictionary<string, OfficeColor> themeColors) {
            if (IsNativeVmlBasicShape(wordShape.VmlShapeNode)) {
                // A legacy shape is white with a black outline unless it or its type says otherwise.
                ApplyNativeVmlShapeStyle(nativeShape, wordShape.VmlShapeNode);
                return;
            }
            ApplyNativeShapePaint(nativeShape, wordShape, themeColors);
            // What a shape does not paint casts no shadow.
            if (nativeShape.FillColor is { A: > 0 } || nativeShape.FillGradient != null ||
                nativeShape.StrokeColor != null && nativeShape.StrokeWidth > 0D && nativeShape.StrokeOpacity is not <= 0D)
                ApplyNativeDrawingShadow(nativeShape, GetNativeWpsShapeProperties(wordShape.WpsShapeNode()), themeColors);
        }

        private static void ApplyNativeShapePaint(OfficeShape nativeShape, WordShape wordShape, IReadOnlyDictionary<string, OfficeColor> themeColors) {
            OfficeXmlNode wpsShape = wordShape.WpsShapeNode();
            OfficeXmlNode shapeProperties = GetNativeWpsShapeProperties(wpsShape);
            if (nativeShape.Kind != OfficeShapeKind.Line) {
                if (HasNativeDrawingNoFill(shapeProperties) || OmitsNativeCustomPathPaint(shapeProperties, fill: true) == true) {
                    nativeShape.FillColor = null;
                } else if (TryGetNativeDrawingGradientFill(shapeProperties, out OfficeLinearGradient? drawingGradient, themeColors)) {
                    nativeShape.FillGradient = drawingGradient;
                } else if (TryGetNativeDrawingSolidFillColor(shapeProperties, out OfficeColor drawingFill, themeColors)) {
                    nativeShape.FillColor = drawingFill;
                } else if (TryApplyNativeShapeThemeFill(nativeShape, wpsShape, shapeProperties, themeColors)) {
                } else {
                    global::OfficeIMO.OfficeColor? fill = ParseNativeColor(wordShape.FillColorValue);
                    if (fill.HasValue) {
                        nativeShape.FillColor = fill.Value;
                    }
                }

                // DrawingML fill alpha is already carried by the solid color or
                // gradient stops. A separate FillOpacity would apply it twice.
            }

            OfficeXmlNode drawingOutline = shapeProperties.IsNone ? default : shapeProperties.Child(A, "ln");
            bool drawingOutlineNoFill = HasNativeDrawingNoFill(drawingOutline) || OmitsNativeCustomPathPaint(shapeProperties, fill: false) == true;
            bool hasDrawingStroke = drawingOutline.Exists && !drawingOutlineNoFill;
            OfficeColor drawingStroke = default;
            bool hasDrawingStrokeColor = hasDrawingStroke && TryGetNativeDrawingSolidFillColor(drawingOutline, out drawingStroke, themeColors);
            double? themeStrokeWidth = null;
            if (!drawingOutlineNoFill && !hasDrawingStrokeColor &&
                TryGetNativeShapeThemeOutline(wpsShape, drawingOutline, themeColors, out drawingStroke, out double themeWidth, out drawingOutlineNoFill)) {
                hasDrawingStrokeColor = true;
                themeStrokeWidth = themeWidth;
            }
            bool drawStroke = !drawingOutlineNoFill &&
                              (nativeShape.Kind == OfficeShapeKind.Line ||
                               wordShape.Stroked == true ||
                               hasDrawingStrokeColor ||
                               (wpsShape.Exists && !string.IsNullOrWhiteSpace(wordShape.StrokeColorValue)));
            if (!drawStroke) {
                nativeShape.StrokeColor = null;
                nativeShape.StrokeWidth = 0;
                return;
            }

            // A line without a color of its own takes the one of its style.
            if (!hasDrawingStrokeColor && nativeShape.Kind == OfficeShapeKind.Line)
                hasDrawingStrokeColor = TryGetNativeStyleOutlineColor(shapeProperties, themeColors, out drawingStroke);
            global::OfficeIMO.OfficeColor? stroke = hasDrawingStrokeColor ? drawingStroke : ParseNativeColor(wordShape.StrokeColorValue);
            OfficeColor strokeColor = stroke ?? OfficeColor.Black;
            // This native shape carries stroke alpha separately for running-canvas admission.
            var strokeRgb = strokeColor.ToNormalizedRgb();
            nativeShape.StrokeColor = OfficeColor.FromNormalizedRgb(strokeRgb.R, strokeRgb.G, strokeRgb.B);
            // Transfer the shared resolver's completed alpha once alongside RGB.
            // Running text-box admission also relies on this separate-opacity contract.
            if (hasDrawingStrokeColor) nativeShape.StrokeOpacity = drawingStroke.A / 255D;
            nativeShape.StrokeWidth = Math.Max(0D, wordShape.StrokeWidthPoints ?? themeStrokeWidth ??
                (GetNativeThemeOutline(shapeProperties).Int64Attr("w") is >= 0L and var themeLineWidth ? themeLineWidth / 12700D : DefaultNativeOutlineWidth));
            nativeShape.StrokeDashStyle = MapNativeDrawingPresetDash(drawingOutline);
            if (wpsShape.Exists) ApplyNativeDrawingLineEnds(nativeShape, drawingOutline);
            else ApplyNativeVmlLineEnds(nativeShape, wordShape.VmlLineNode().Child(V, "stroke"));
        }

        /// <summary>The color of the theme line that a shape's style refers to. The theme line can change the color that the style gives it.</summary>
        private static bool TryGetNativeStyleOutlineColor(OfficeXmlNode shapeProperties, IReadOnlyDictionary<string, OfficeColor> themeColors, out OfficeColor color) {
            color = default;
            if (shapeProperties.IsNone) return false;
            OfficeXmlNode reference = shapeProperties.Parent.Child(Wps, "style").Child(A, "lnRef");
            if (ParseUInt32(reference.Attr("idx")) is not > 0U || !TryGetNativeDrawingColor(reference, out color, themeColors)) return false;
            var colors = themeColors.ToDictionary(entry => entry.Key, entry => entry.Value, StringComparer.Ordinal);
            colors["phClr"] = color;
            if (TryGetNativeDrawingSolidFillColor(GetNativeThemeOutline(shapeProperties), out OfficeColor themed, colors)) color = themed;
            return true;
        }

        /// <summary>The line of the theme that a shape's style refers to, or <see cref="OfficeXmlNode.None"/>.</summary>
        private static OfficeXmlNode GetNativeThemeOutline(OfficeXmlNode shapeProperties) {
            if (shapeProperties.IsNone) return default;
            uint? index = ParseUInt32(shapeProperties.Parent.Child(Wps, "style").Child(A, "lnRef").Attr("idx"));
            if (index is not > 0U) return default;
            OfficeXmlNode theme = shapeProperties.PackageThemeNode();
            if (theme.IsNone) return default;
            return theme.Child(A, "themeElements").Child(A, "fmtScheme").Child(A, "lnStyleLst").Elements()
                .Where(child => child.Is(A, "ln")).Skip((int)Math.Min(index.Value, int.MaxValue) - 1).FirstOrDefault();
        }

        private static bool IsNativePlainThemeOutline(OfficeXmlNode line) =>
            line.Exists && line.Child(A, "solidFill").Exists && line.Child(A, "custDash").IsNone &&
            line.Child(A, "prstDash").Attr("val") is null or "solid" && line.Attr("cmpd") is null or "sng";

        private static OfficeStrokeDashStyle MapNativeDrawingPresetDash(OfficeXmlNode outline) {
            OfficeXmlNode presetDash = outline.IsNone ? default : outline.Child(A, "prstDash");
            string? value = presetDash.Attr("val");
            if (string.IsNullOrWhiteSpace(value)) {
                return OfficeStrokeDashStyle.Solid;
            }

            if (value!.IndexOf("Dot", StringComparison.OrdinalIgnoreCase) >= 0 &&
                value.IndexOf("Dash", StringComparison.OrdinalIgnoreCase) >= 0) {
                return OfficeStrokeDashStyle.DashDot;
            }

            if (value.IndexOf("Dot", StringComparison.OrdinalIgnoreCase) >= 0) {
                return OfficeStrokeDashStyle.Dot;
            }

            return value.IndexOf("Dash", StringComparison.OrdinalIgnoreCase) >= 0
                ? OfficeStrokeDashStyle.Dash
                : OfficeStrokeDashStyle.Solid;
        }

        private static (double X, double Y) ParseNativeShapePoint(string value) {
            string[] parts = value.Split(',');
            if (parts.Length != 2) {
                return (0D, 0D);
            }

            return (ParseNativeShapePointPart(parts[0]), ParseNativeShapePointPart(parts[1]));
        }

        private static double ParseNativeShapePointPart(string value) {
            string normalized = value.Trim();
            if (string.IsNullOrWhiteSpace(normalized)) {
                return 0D;
            }

            double? resolved = ResolveNativeVmlLength(normalized, 0D, 0D);
            if (resolved.HasValue) {
                return resolved.Value;
            }

            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out double result) ? result : 0D;
        }

    }
}
