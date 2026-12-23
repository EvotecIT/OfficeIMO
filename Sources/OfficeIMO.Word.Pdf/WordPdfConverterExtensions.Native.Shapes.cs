using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private const double MinimumNativeShapeSceneExtent = 0.75D;

        private static bool RenderNativeShape(INativePdfFlow pdf, WordShape shape, double spacingAfter = 6D, NativeObjectParagraphSpacing? paragraphSpacing = null) {
            if (shape == null) {
                return false;
            }
            bool alignToLineTop = shape.DrawingNode().IsNone ||
                (shape.TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout) && layout.Placement == WordDrawingPlacementKind.Anchored);
            // Hidden flow shapes retain their occupied line height while omitting paint.
            if (shape.Hidden == true && GetNativeShapeDimensions(shape) is { Height: > 0D } dimensions) {
                RenderNativeFlowObject(pdf, paragraphSpacing,
                    flow => flow.Spacer(dimensions.Height + spacingAfter), alignToLineTop);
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
                OfficeDrawing scene = new OfficeDrawing(Math.Max(nativeShape.Width, MinimumNativeShapeSceneExtent),
                    Math.Max(nativeShape.Height, MinimumNativeShapeSceneExtent)).AddShape(nativeShape, 0D, 0D);
                RenderNativeFlowObject(pdf, paragraphSpacing,
                    flow => flow.Drawing(scene, global::OfficeIMO.OfficeAlignment.Left, spacingAfter: spacingAfter,
                        style: new PdfCore.PdfDrawingStyle { ConstrainToContentWidth = true, ConstrainToContentHeight = true }), alignToLineTop);
                return true;
            }

            RenderNativeFlowObject(pdf, paragraphSpacing,
                flow => flow.Shape(nativeShape, global::OfficeIMO.OfficeAlignment.Left, spacingAfter: spacingAfter), alignToLineTop);
            return true;
        }

        /// <summary>
        /// Draws a floating DrawingML shape that leaves the text alone at its anchor position, behind or in front of the
        /// text, as Word does, instead of placing it in the flow where it would push the following content down.
        /// </summary>
        private static bool TryAddNativeAnchoredShape(INativePdfFlow pdf, WordShape shape, PdfCore.PdfParagraphStyle style,
            WordSection? section, WordPdfExportOptions? options) {
            OfficeXmlNode drawing = shape.DrawingNode();
            if (!TryPrepareNativeAnchoredShape(shape, section, options, pdf.PageSize, out OfficeShape? nativeShape,
                    out WordDrawingLayoutInfo layout, out global::OfficeIMO.OfficeInsets margins,
                    out NativeAnchoredImagePlacement placement)) return false;
            ReportNativeLineRelativeApproximation(shape._document, drawing, layout, options, "body shape", "shape");

            var canvas = new PdfCore.PdfPageCanvas();
            // An anchor may sit above or left of its origin or reach past the page edge, so the offset is a transform.
            var content = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            content.Shape(nativeShape!, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D));
            (double Width, double Height) size = GetNativeShapeDimensions(shape) ?? (nativeShape!.Width, nativeShape.Height);
            canvas.Effect(CreateNativeDrawingPlacement(placement.X, placement.Y, size.Width, size.Height,
                    GetNativeDrawingRotation(GetNativeWpsShapeProperties(shape.WpsShapeNode()))), 1D,
                nested => nested.AddItems(content.Items));
            AddNativeGroupCanvas(style, canvas, placement.ParagraphY, layout.RelativeHeight,
                placement.MarginX ? margins.Left.ToPoints() : null, inFrontOfText: !IsNativeBehindText(layout), fromFirstLine: placement.FirstLineY);
            return true;
        }

        /// <summary>Builds a floating shape that leaves the text alone and resolves its position without painting it.</summary>
        private static bool TryPrepareNativeAnchoredShape(WordShape shape, WordSection? section, WordPdfExportOptions? options,
            global::OfficeIMO.OfficePageSize pageSize, out OfficeShape? nativeShape, out WordDrawingLayoutInfo layout,
            out global::OfficeIMO.OfficeInsets margins, out NativeAnchoredImagePlacement placement, bool storedMargins = false) {
            nativeShape = null;
            layout = null!;
            placement = default;
            margins = section == null
                ? global::OfficeIMO.OfficeInsets.Uniform(global::OfficeIMO.OfficeLength.Points(0D))
                // Deciding how a header or footer is laid out cannot wait for the margins that layout expands.
                : storedMargins ? GetNativeMargins(section, options, (0D, 0D)) : GetNativeMargins(section, options);
            OfficeXmlNode drawing = shape.DrawingNode();
            if (drawing.Child(Wp, "anchor").IsNone || shape.Hidden == true ||
                !WordConverterNodes.TryReadDrawingLayout(drawing, out layout) ||
                layout.WrapKind != WordDrawingWrapKind.None || GetNativeShapeDimensions(shape) is not { } size) return false;
            nativeShape = CreateNativeShape(shape);
            // A straight line has no extent across it.
            return nativeShape != null && TryResolveNativeAnchoredImagePlacement(shape._document, drawing, layout, section, pageSize,
                margins, Math.Max(size.Width, 0.001D), Math.Max(size.Height, 0.001D), out placement);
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

        private static OfficeShape? CreateNativeShape(WordShape shape) {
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
                (double Width, double Height)? dimensions = GetNativeShapeDimensions(shape);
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
                        ParseBoolean(transform.Attr("flipH")) == true, ParseBoolean(transform.Attr("flipV")) == true);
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
            // A horizontal or vertical line has no extent across it.
            bool line = cx is >= 0 && cy is >= 0 && (cx.Value > 0 || cy.Value > 0) &&
                TryGetNativeDrawingPreset(shape, out string? preset) && IsNativeDrawingLinePreset(preset);
            if (!cx.HasValue || !cy.HasValue || !line && (cx.Value <= 0 || cy.Value <= 0)) {
                return null;
            }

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
            bool horizontalFlip, bool verticalFlip) =>
            OfficeShapePresets.TryCreate(presetName, width, height, horizontalFlip, verticalFlip, out OfficeShape? shape)
                ? shape
                : null;

        private static bool IsNativeDrawingLinePreset(string? presetName) {
            if (string.IsNullOrWhiteSpace(presetName)) {
                return false;
            }

            string normalized = presetName!.Trim();
            return string.Equals(normalized, "line", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(normalized, "straightConnector1", StringComparison.OrdinalIgnoreCase);
        }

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

            global::OfficeIMO.OfficeColor? stroke = hasDrawingStrokeColor ? drawingStroke : ParseNativeColor(wordShape.StrokeColorValue);
            OfficeColor strokeColor = stroke ?? OfficeColor.Black;
            // This native shape carries stroke alpha separately for running-canvas admission.
            var strokeRgb = strokeColor.ToNormalizedRgb();
            nativeShape.StrokeColor = OfficeColor.FromNormalizedRgb(strokeRgb.R, strokeRgb.G, strokeRgb.B);
            // Transfer the shared resolver's completed alpha once alongside RGB.
            // Running text-box admission also relies on this separate-opacity contract.
            if (hasDrawingStrokeColor) nativeShape.StrokeOpacity = drawingStroke.A / 255D;
            nativeShape.StrokeWidth = Math.Max(0D, wordShape.StrokeWidthPoints ?? themeStrokeWidth ??
                (GetNativeThemeOutline(shapeProperties).Int64Attr("w") is >= 0L and var themeLineWidth ? themeLineWidth / 12700D : 1D));
            nativeShape.StrokeDashStyle = MapNativeDrawingPresetDash(drawingOutline);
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
