using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>A text box of a DrawingML shape group, placed in the group's drawing in points.</summary>
internal readonly record struct WordShapeGroupTextBox(
    OfficeXmlNode Shape, OfficeXmlNode Content, double X, double Y, double Width, double Height, double Rotation);

/// <summary>
/// Word shapes and DrawingML shape groups as shared drawings for converters that draw them: a shape's preset or VML
/// geometry with its fill and outline (including the theme colors its shape style refers to), and a group's shapes at
/// their places in the group. Text in a shape is left to the caller, which converts it as document text.
/// </summary>
internal static class WordShapeDrawing {
    private const double EmusPerPoint = 12700D;
    private const double DegreesPerRotationUnit = 60000D;
    // An outline without a width is drawn at Word's default line weight.
    private const double DefaultStrokePoints = 0.75D;
    internal const int MaximumGroupDepth = 32;
    private const double MinimumCanvasPoints = 0.01D;
    private const long MaximumPictureBytes = 64L * 1024L * 1024L;

    /// <summary>
    /// A drawing of one shape at its own size plus room for half its outline on each side, or null when its geometry has
    /// no shared form or nothing of it would be visible.
    /// </summary>
    internal static OfficeDrawing? CreateShapeDrawing(WordShape shape) {
        if (shape.Hidden == true) return null;
        OfficeXmlNode vml = shape.VmlShapeNode;
        OfficeShape? geometry;
        double width, height;
        if (vml.Is(WordXml.V, "line")) {
            (double startX, double startY) = ParseVmlPoint(vml.Attribute("from"));
            (double endX, double endY) = ParseVmlPoint(vml.Attribute("to"));
            if (startX == endX && startY == endY) return null;
            double left = Math.Min(startX, endX), top = Math.Min(startY, endY);
            width = Math.Abs(endX - startX);
            height = Math.Abs(endY - startY);
            geometry = OfficeShape.Line(startX - left, startY - top, endX - left, endY - top);
        } else if (vml.Is(WordXml.V, "polyline")) {
            // A polyline is drawn at its points, which need no stored size.
            geometry = CreateVmlPolyline(vml);
            if (geometry == null) return null;
            width = geometry.Width;
            height = geometry.Height;
        } else {
            width = shape.Width.ToPoints();
            height = shape.Height.ToPoints();
            if (width <= 0D || height <= 0D) return null;
            geometry = vml.IsNone
                ? CreatePresetGeometry(shape.DrawingShapeNode, width, height)
                : CreateVmlGeometry(shape, vml, width, height);
        }
        if (geometry == null) return null;

        OfficeXmlNode colorScheme = ReadColorScheme(shape._document);
        if (vml.IsNone) ApplyDrawingPaint(geometry, shape.DrawingShapeNode, colorScheme);
        else ApplyVmlPaint(geometry, shape);
        if (!IsVisible(geometry)) return null;

        double margin = geometry.StrokeColor != null ? geometry.StrokeWidth / 2D : 0D;
        var drawing = new OfficeDrawing(Math.Max(width + 2D * margin, 1D), Math.Max(height + 2D * margin, 1D));
        drawing.AddShape(geometry, margin, margin);
        return drawing;
    }

    /// <summary>The clockwise rotation, in degrees, a DrawingML shape's transform gives it.</summary>
    internal static double GetDrawingRotation(OfficeXmlNode wpsShape) {
        OfficeXmlNode transform = wpsShape.Elements(WordXml.Wps, "spPr").FirstOrDefault().Child(WordXml.A, "xfrm");
        return (transform.Int64Attribute("rot") ?? 0L) / DegreesPerRotationUnit;
    }

    /// <summary>The clockwise rotation, in degrees, a drawing's DrawingML group gives the whole group.</summary>
    internal static double GetGroupRotation(OfficeXmlNode drawing) {
        OfficeXmlNode group = WordFieldInventory.EnumerateFieldContent(drawing).FirstOrDefault(node => node.Is(WordXml.Wpg, "wgp"));
        OfficeXmlNode transform = group.Elements().FirstOrDefault(child => child.LocalName == "grpSpPr").Child(WordXml.A, "xfrm");
        return (transform.Int64Attribute("rot") ?? 0L) / DegreesPerRotationUnit;
    }

    /// <summary>
    /// A drawing of a DrawingML group at the given size: each shape at its place, the frames of its text boxes included,
    /// with the text boxes listed for the caller to lay their text over the drawing. Picture objects and other
    /// content in the group are not drawn; <paramref name="omittedContent"/> says whether there was any.
    /// </summary>
    internal static OfficeDrawing? CreateGroupDrawing(WordParagraph run, OfficeXmlNode drawing, double width, double height,
        List<WordShapeGroupTextBox> textBoxes, out bool omittedContent, CancellationToken cancellationToken) =>
        CreateGroupDrawing(run, drawing, WordFieldInventory.EnumerateFieldContent(drawing).FirstOrDefault(node => node.Is(WordXml.Wpg, "wgp")),
            width, height, textBoxes, out omittedContent, cancellationToken);

    /// <summary>As above, for a group that stands for the drawing, such as the shapes of a SmartArt diagram.</summary>
    internal static OfficeDrawing? CreateGroupDrawing(WordParagraph run, OfficeXmlNode drawing, OfficeXmlNode group, double width, double height,
        List<WordShapeGroupTextBox> textBoxes, out bool omittedContent, CancellationToken cancellationToken) {
        omittedContent = false;
        if (group.IsNone || width <= 0D || height <= 0D) return null;
        var scene = new OfficeDrawing(width, height);
        OfficeXmlNode colorScheme = ReadColorScheme(run._document);
        bool visible = AddGroupChildren(scene, group, 0D, 0D, width, height, run, drawing, colorScheme, new GroupPictures(), textBoxes,
            ref omittedContent, 0, cancellationToken);
        return visible || textBoxes.Count > 0 ? scene : null;
    }

    private static bool AddGroupChildren(OfficeDrawing scene, OfficeXmlNode group, double left, double top, double width, double height,
        WordParagraph run, OfficeXmlNode drawing, OfficeXmlNode colorScheme, GroupPictures pictures, List<WordShapeGroupTextBox> textBoxes,
        ref bool omittedContent, int depth, CancellationToken cancellationToken) {
        if (depth >= MaximumGroupDepth) throw new InvalidDataException($"Word shape group nesting exceeds the limit of {MaximumGroupDepth} levels.");
        OfficeXmlNode transform = group.Elements().FirstOrDefault(child => child.LocalName == "grpSpPr").Child(WordXml.A, "xfrm");
        OfficeXmlNode childOffset = transform.Child(WordXml.A, "chOff");
        OfficeXmlNode childExtent = transform.Child(WordXml.A, "chExt");
        // A group without its own child space places its children in its outer space.
        double childLeft = childOffset.Int64Attribute("x") ?? transform.Child(WordXml.A, "off").Int64Attribute("x") ?? 0L;
        double childTop = childOffset.Int64Attribute("y") ?? transform.Child(WordXml.A, "off").Int64Attribute("y") ?? 0L;
        double childWidth = childExtent.Int64Attribute("cx") ?? transform.Child(WordXml.A, "ext").Int64Attribute("cx") ?? 0L;
        double childHeight = childExtent.Int64Attribute("cy") ?? transform.Child(WordXml.A, "ext").Int64Attribute("cy") ?? 0L;
        if (childWidth <= 0D || childHeight <= 0D) {
            // Children with no space to be placed in are not drawn.
            omittedContent |= group.Elements().Any(child => child.LocalName is not ("cNvPr" or "cNvGrpSpPr" or "grpSpPr" or "extLst" or "nvGrpSpPr"));
            return false;
        }
        double scaleX = width / childWidth, scaleY = height / childHeight;

        bool visible = false;
        foreach (OfficeXmlNode child in group.Elements()) {
            cancellationToken.ThrowIfCancellationRequested();
            if (child.LocalName is "cNvPr" or "cNvGrpSpPr" or "grpSpPr" or "extLst" or "nvGrpSpPr") continue;
            bool nested = child.Is(WordXml.Wpg, "grpSp");
            if (!nested && !child.Is(WordXml.Wps, "wsp")) {
                omittedContent = true;
                continue;
            }
            OfficeXmlNode childTransform = child.Elements().FirstOrDefault(item => item.LocalName == (nested ? "grpSpPr" : "spPr"))
                .Child(WordXml.A, "xfrm");
            OfficeXmlNode offset = childTransform.Child(WordXml.A, "off");
            OfficeXmlNode extent = childTransform.Child(WordXml.A, "ext");
            if (extent.Int64Attribute("cx") is not long extentWidth || extent.Int64Attribute("cy") is not long extentHeight) {
                omittedContent = true;
                continue;
            }
            double x = left + ((offset.Int64Attribute("x") ?? 0L) - childLeft) * scaleX;
            double y = top + ((offset.Int64Attribute("y") ?? 0L) - childTop) * scaleY;
            double shapeWidth = extentWidth * scaleX, shapeHeight = extentHeight * scaleY;
            double rotation = (childTransform.Int64Attribute("rot") ?? 0L) / DegreesPerRotationUnit;
            if (nested) {
                if (rotation == 0D) {
                    visible |= AddGroupChildren(scene, child, x, y, shapeWidth, shapeHeight, run, drawing, colorScheme, pictures, textBoxes,
                        ref omittedContent, depth + 1, cancellationToken);
                    continue;
                }
                // A rotated group turns its shapes and the frames of its text boxes about its center.
                var rotatedGroup = new OfficeDrawing(scene.Width, scene.Height);
                int firstTextBox = textBoxes.Count;
                bool groupVisible = AddGroupChildren(rotatedGroup, child, x, y, shapeWidth, shapeHeight, run, drawing, colorScheme, pictures, textBoxes,
                    ref omittedContent, depth + 1, cancellationToken);
                double centerX = x + shapeWidth / 2D, centerY = y + shapeHeight / 2D;
                if (groupVisible) scene.AddEffectDrawing(rotatedGroup, OfficeTransform.RotateDegrees(rotation, centerX, centerY));
                for (int index = firstTextBox; index < textBoxes.Count; index++) {
                    textBoxes[index] = RotateTextBox(textBoxes[index], rotation, centerX, centerY);
                }
                visible |= groupVisible;
                continue;
            }

            OfficeXmlNode content = child.Elements(WordXml.Wps, "txbx").FirstOrDefault().WChild("txbxContent");
            if (!content.IsNone) textBoxes.Add(new WordShapeGroupTextBox(child, content, x, y, shapeWidth, shapeHeight, rotation));

            OfficeXmlNode properties = child.Elements(WordXml.Wps, "spPr").FirstOrDefault();
            if (properties.Child(WordXml.A, "blipFill") is { Exists: true } picture) {
                if (CreatePictureFill(picture, pictures, CreatePresetGeometry(child, shapeWidth, shapeHeight), shapeWidth, shapeHeight) is { } filled) {
                    scene.AddEffectDrawing(filled, OfficeTransform.RotateDegrees(rotation, shapeWidth / 2D, shapeHeight / 2D).Then(OfficeTransform.Translate(x, y)));
                    visible = true;
                } else omittedContent = true;
            }
            if (CreateGeometry(properties, shapeWidth, shapeHeight) is { IsPlain: false } parts) {
                // The parts of a preset have tones of its fill, and some have no outline.
                var pieces = new OfficeDrawing(Math.Max(shapeWidth, MinimumCanvasPoints), Math.Max(shapeHeight, MinimumCanvasPoints));
                foreach (OfficePresetPart part in parts.Parts) {
                    OfficeShape piece = part.Shape.Clone();
                    ApplyDrawingPaint(piece, child, colorScheme);
                    if (part.Fill == OfficePresetPartFill.None) piece.FillColor = null;
                    if (piece.FillColor == null) piece.FillGradient = null;
                    else {
                        piece.FillColor = part.Tone(piece.FillColor.Value);
                        if (piece.FillGradient is { } gradient && part.Fill != OfficePresetPartFill.Normal) {
                            piece.FillGradient = OfficeLinearGradient.CreateImported(gradient.StartX, gradient.StartY, gradient.EndX, gradient.EndY,
                                gradient.Stops.Select(stop => new OfficeGradientStop(stop.Offset, part.Tone(stop.Color))).ToList());
                        }
                    }
                    if (!part.Stroked) (piece.StrokeColor, piece.StrokeWidth) = (null, 0D);
                    if (IsVisible(piece)) pieces.AddShapeForClippedRendering(piece, 0D, 0D);
                }
                if (pieces.Shapes.Count == 0) continue;
                scene.AddEffectDrawing(pieces, OfficeTransform.RotateDegrees(rotation, shapeWidth / 2D, shapeHeight / 2D).Then(OfficeTransform.Translate(x, y)));
                visible = true;
                continue;
            }
            OfficeShape? geometry = CreatePresetGeometry(child, shapeWidth, shapeHeight);
            if (geometry == null) {
                // A text box keeps its text over the drawing, but its frame is still missing from it.
                omittedContent = true;
                continue;
            }
            ApplyDrawingPaint(geometry, child, colorScheme);
            if (!IsVisible(geometry)) continue;
            // A child is placed as the group's coordinates put it, so one that ends at the group's edge stays drawn when
            // the scaled edge rounds past it, and one that reaches beyond the group is cut at the drawing's edge.
            if (rotation == 0D) {
                scene.AddShapeForClippedRendering(geometry, x, y);
            } else {
                var rotated = new OfficeDrawing(scene.Width, scene.Height);
                rotated.AddShapeForClippedRendering(geometry, x, y);
                scene.AddEffectDrawing(rotated, OfficeTransform.RotateDegrees(rotation, x + shapeWidth / 2D, y + shapeHeight / 2D));
            }
            visible = true;
        }
        return visible;
    }

    private static WordShapeGroupTextBox RotateTextBox(WordShapeGroupTextBox textBox, double degrees, double centerX, double centerY) {
        double radians = degrees * Math.PI / 180D, cos = Math.Cos(radians), sin = Math.Sin(radians);
        double boxCenterX = textBox.X + textBox.Width / 2D - centerX, boxCenterY = textBox.Y + textBox.Height / 2D - centerY;
        double rotatedX = centerX + boxCenterX * cos - boxCenterY * sin, rotatedY = centerY + boxCenterX * sin + boxCenterY * cos;
        return textBox with {
            X = rotatedX - textBox.Width / 2D,
            Y = rotatedY - textBox.Height / 2D,
            Rotation = textBox.Rotation + degrees,
        };
    }

    private static OfficeShape? CreatePresetGeometry(OfficeXmlNode wpsShape, double width, double height) {
        OfficeXmlNode properties = wpsShape.Elements(WordXml.Wps, "spPr").FirstOrDefault();
        string? preset = properties.Child(WordXml.A, "prstGeom").Attribute("prst");
        if (string.IsNullOrWhiteSpace(preset)) {
            // A shape with no geometry at all is Word's rectangle.
            return properties.Child(WordXml.A, "custGeom").IsNone ? OfficeShape.Rectangle(width, height)
                : CreateGeometry(properties, width, height)?.Outline;
        }
        OfficeXmlNode transform = properties.Child(WordXml.A, "xfrm");
        bool flipHorizontal = IsOn(transform.Attribute("flipH")), flipVertical = IsOn(transform.Attribute("flipV"));
        if (preset is "line" or "straightConnector1") {
            // A line whose ends meet has no length to draw.
            if (width == 0D && height == 0D) return null;
            double startX = flipHorizontal ? width : 0D, endX = flipHorizontal ? 0D : width;
            double startY = flipVertical ? height : 0D, endY = flipVertical ? 0D : height;
            return OfficeShape.Line(startX, startY, endX, endY);
        }
        return OfficeShapePresets.TryCreate(preset, width, height, OfficeDrawingGeometryReader.ReadAdjustmentValues(properties.Child(WordXml.A, "prstGeom").Child(WordXml.A, "avLst")),
            out OfficeShape? shape, horizontalFlip: flipHorizontal, verticalFlip: flipVertical) ? shape : null;
    }

    // The parts of a preset or custom geometry, or null when it has no shared form. A mirrored custom geometry has none.
    private static OfficePresetGeometry? CreateGeometry(OfficeXmlNode properties, double width, double height) {
        OfficeXmlNode transform = properties.Child(WordXml.A, "xfrm"), custom = properties.Child(WordXml.A, "custGeom"), preset = properties.Child(WordXml.A, "prstGeom");
        bool flipHorizontal = IsOn(transform.Attribute("flipH")), flipVertical = IsOn(transform.Attribute("flipV"));
        OfficePresetGeometry? geometry;
        if (custom.Exists) return !flipHorizontal && !flipVertical && width > 0D && height > 0D &&
            OfficeDrawingGeometryReader.TryCreateCustomGeometry(custom, width, height, 1D, 1D, out geometry) ? geometry : null;
        return preset.Attribute("prst") is not (null or "" or "line" or "straightConnector1") &&
            OfficeShapePresets.TryCreateGeometry(preset.Attribute("prst"), width, height, OfficeDrawingGeometryReader.ReadAdjustmentValues(preset.Child(WordXml.A, "avLst")),
                out geometry, horizontalFlip: flipHorizontal, verticalFlip: flipVertical) ? geometry : null;
    }

    /// <summary>The pictures of a group. Shapes that show the same one share its bytes, and all that is drawn has one limit.</summary>
    private sealed class GroupPictures {
        private readonly Dictionary<(string? Part, string Relationship), byte[]?> _pictures = new();
        private long _drawnBytes;

        internal byte[]? Read(OfficeXmlNode fill) {
            if (fill.Child(WordXml.A, "blip").Attribute(WordXml.R, "embed") is not { Length: > 0 } relationship) return null;
            var key = (WordPackageView.OwnedPartContaining(fill)?.PartName, relationship);
            if (!_pictures.TryGetValue(key, out byte[]? bytes)) {
                if (!fill.TryGetRelatedImagePartBytes(relationship, MaximumPictureBytes - _drawnBytes, out bytes)) bytes = null;
                _pictures[key] = bytes;
            }
            // Every shape writes the picture again.
            if (bytes == null || bytes.LongLength > MaximumPictureBytes - _drawnBytes) return null;
            _drawnBytes += bytes.LongLength;
            return bytes;
        }
    }

    // A picture stretched over a shape, inside its outline.
    private static OfficeDrawing? CreatePictureFill(OfficeXmlNode fill, GroupPictures pictures, OfficeShape? outline, double width, double height) {
        if (outline == null || width <= 0D || height <= 0D || fill.Child(WordXml.A, "stretch") is not { Exists: true } stretch ||
            pictures.Read(fill) is not { } bytes ||
            !OfficeImageReader.TryIdentify(bytes, null, out OfficeImageInfo info) || info.Format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Gif)) return null;
        OfficeXmlNode source = fill.Child(WordXml.A, "srcRect"), target = stretch.Child(WordXml.A, "fillRect");
        static double Edge(OfficeXmlNode rectangle, string name) => (rectangle.Int32Attribute(name) ?? 0) / 100000D;
        double left = Edge(source, "l"), top = Edge(source, "t"), right = Edge(source, "r"), bottom = Edge(source, "b");
        double targetWidth = 1D - Edge(target, "l") - Edge(target, "r"), targetHeight = 1D - Edge(target, "t") - Edge(target, "b");
        if (left < 0D || top < 0D || right < 0D || bottom < 0D || left + right >= 1D || top + bottom >= 1D || targetWidth <= 0D || targetHeight <= 0D) return null;
        OfficeClipPath clip = outline.Kind switch {
            OfficeShapeKind.Ellipse => OfficeClipPath.Path(width, height, OfficeShapePresets.CreateEllipsePath(width / 2D, height / 2D, width / 2D, height / 2D, true)),
            OfficeShapeKind.RoundedRectangle => OfficeClipPath.RoundedRectangle(width, height, outline.CornerRadius),
            OfficeShapeKind.Path => OfficeClipPath.Path(width, height, outline.PathCommands),
            _ => OfficeClipPath.Rectangle(width, height)
        };
        return new OfficeDrawing(width, height).AddClippedImageSharedWithInterpolation(bytes, null, new OfficeImageProjection(
            new OfficeImagePlacement(Edge(target, "l") * width, Edge(target, "t") * height, targetWidth * width, targetHeight * height),
            new OfficeImageSourceCrop(left, top, right, bottom)), interpolate: true, 0D, 0D, clip);
    }

    private static OfficeShape? CreateVmlGeometry(WordShape shape, OfficeXmlNode vml, double width, double height) {
        switch (vml.LocalName) {
            case "oval":
                return OfficeShape.Ellipse(width, height);
            case "roundrect":
                double arcSize = Math.Max(0D, Math.Min(1D, shape.ArcSize ?? 0.2D));
                return OfficeShape.RoundedRectangle(width, height, Math.Min(width, height) * arcSize / 2D);
            case "rect":
                return OfficeShape.Rectangle(width, height);
            default:
                // A v:shape draws a type or path; only a plain one reads as Word's rectangle.
                return string.IsNullOrEmpty(vml.Attribute("path")) && string.IsNullOrEmpty(vml.Attribute("type"))
                    ? OfficeShape.Rectangle(width, height) : null;
        }
    }

    // A VML polyline is open: its outline joins its points in order and closes only when its last point is its first,
    // while its fill covers the area the points enclose. A polyline along one line keeps a hairline canvas for its outline.
    private static OfficeShape? CreateVmlPolyline(OfficeXmlNode vml) {
        var points = new List<OfficePoint>();
        foreach (string token in (vml.Attribute("points") ?? string.Empty).Split(new[] { ' ', ';' }, StringSplitOptions.RemoveEmptyEntries)) {
            string[] parts = token.Split(',');
            if (parts.Length != 2) return null;
            points.Add(new OfficePoint(ParseVmlLength(parts[0]), ParseVmlLength(parts[1])));
        }
        if (points.Count < 2) return null;
        double left = points.Min(point => point.X), top = points.Min(point => point.Y);
        double width = points.Max(point => point.X) - left, height = points.Max(point => point.Y) - top;
        if (width <= 0D && height <= 0D) return null;
        var commands = new List<OfficePathCommand>(points.Count);
        for (int i = 0; i < points.Count; i++) {
            double x = points[i].X - left, y = points[i].Y - top;
            commands.Add(i == 0 ? OfficePathCommand.MoveTo(x, y) : OfficePathCommand.LineTo(x, y));
        }
        return OfficeShape.Path(Math.Max(width, MinimumCanvasPoints), Math.Max(height, MinimumCanvasPoints), commands);
    }

    private static void ApplyDrawingPaint(OfficeShape geometry, OfficeXmlNode wpsShape, OfficeXmlNode colorScheme) {
        OfficeXmlNode properties = wpsShape.Elements(WordXml.Wps, "spPr").FirstOrDefault();
        OfficeXmlNode style = wpsShape.Elements(WordXml.Wps, "style").FirstOrDefault();
        geometry.FillColor = null;
        if (geometry.Kind != OfficeShapeKind.Line) {
            OfficeXmlNode fill = properties.Elements().FirstOrDefault(child => child.NamespaceId == WordXml.A &&
                child.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill" or "blipFill" or "grpFill");
            if (fill.IsNone) {
                OfficeXmlNode reference = style.Child(WordXml.A, "fillRef");
                if (reference.Int32Attribute("idx") is > 0) geometry.FillColor = OfficeXmlThemeColors.ResolveColor(reference, colorScheme);
            } else if (fill.LocalName == "solidFill") {
                geometry.FillColor = OfficeXmlThemeColors.ResolveColor(fill, colorScheme);
            } else if (fill.LocalName == "gradFill") {
                // A gradient that does not run in a line reads as its first stop's color.
                geometry.FillColor = OfficeXmlThemeColors.ResolveColor(fill.Child(WordXml.A, "gsLst").Child(WordXml.A, "gs"), colorScheme);
                geometry.FillGradient = ReadLinearGradient(fill, colorScheme, geometry.Width, geometry.Height);
            }
        }

        OfficeXmlNode outline = properties.Child(WordXml.A, "ln");
        OfficeXmlNode outlineFill = outline.Elements().FirstOrDefault(child => child.NamespaceId == WordXml.A &&
            child.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill");
        OfficeColor? stroke = null;
        if (outlineFill.IsNone) {
            OfficeXmlNode reference = style.Child(WordXml.A, "lnRef");
            if (reference.Int32Attribute("idx") is > 0) stroke = OfficeXmlThemeColors.ResolveColor(reference, colorScheme);
        } else if (outlineFill.LocalName == "solidFill") {
            stroke = OfficeXmlThemeColors.ResolveColor(outlineFill, colorScheme);
        } else if (outlineFill.LocalName == "gradFill") {
            stroke = OfficeXmlThemeColors.ResolveColor(outlineFill.Child(WordXml.A, "gsLst").Child(WordXml.A, "gs"), colorScheme);
        }
        geometry.StrokeColor = stroke;
        geometry.StrokeWidth = stroke == null ? 0D
            : outline.Int64Attribute("w") is long emus && emus > 0 ? emus / EmusPerPoint : DefaultStrokePoints;
        geometry.StrokeDashStyle = MapDash(outline.Child(WordXml.A, "prstDash").Attribute("val"));
    }

    private static OfficeLinearGradient? ReadLinearGradient(OfficeXmlNode fill, OfficeXmlNode colorScheme, double width, double height) {
        OfficeXmlNode line = fill.Child(WordXml.A, "lin");
        if (line.IsNone) return null;
        var stops = new List<OfficeGradientStop>();
        foreach (OfficeXmlNode stop in fill.Child(WordXml.A, "gsLst").Children(WordXml.A, "gs")) {
            if (OfficeXmlThemeColors.ResolveColor(stop, colorScheme) is not { } color) return null;
            stops.Add(new OfficeGradientStop(Math.Max(0D, Math.Min(1D, (WordSmartArtText.ReadPercent(stop.Attribute("pos")) ?? 0D))), color));
        }
        if (stops.Count < 2) return null;
        stops = stops.OrderBy(stop => stop.Offset).ToList();
        // The first and last colours go on to the ends.
        if (stops[0].Offset > 0D) stops.Insert(0, new OfficeGradientStop(0D, stops[0].Color));
        if (stops[stops.Count - 1].Offset < 1D) stops.Add(new OfficeGradientStop(1D, stops[stops.Count - 1].Color));
        return OfficeLinearGradient.FromOfficeAngle(stops, (line.Int64Attribute("ang") ?? 0L) / DegreesPerRotationUnit, IsOn(line.Attribute("scaled")), width, height);
    }

    private static void ApplyVmlPaint(OfficeShape geometry, WordShape shape) {
        OfficeXmlNode vml = shape.VmlShapeNode;
        geometry.FillColor = null;
        // A VML shape is filled white and outlined in black unless it says otherwise.
        if (geometry.Kind != OfficeShapeKind.Line && !IsOff(vml.Attribute("filled"))) {
            geometry.FillColor = string.IsNullOrEmpty(vml.Attribute("fillcolor")) ? OfficeColor.White
                : shape.FillColor == OfficeColor.Transparent ? null : shape.FillColor;
        }
        if (shape.Stroked == false) {
            geometry.StrokeColor = null;
            geometry.StrokeWidth = 0D;
            return;
        }
        geometry.StrokeColor = string.IsNullOrEmpty(vml.Attribute("strokecolor")) ? OfficeColor.Black
            : shape.StrokeColor == OfficeColor.Transparent ? null : shape.StrokeColor;
        geometry.StrokeWidth = shape.StrokeWidthPoints is double weight && weight > 0D ? weight : DefaultStrokePoints;
    }

    private static bool IsVisible(OfficeShape geometry) =>
        geometry.FillColor is { A: > 0 } || geometry.StrokeColor is { A: > 0 } && geometry.StrokeWidth > 0D;

    private static OfficeStrokeDashStyle MapDash(string? value) {
        if (string.IsNullOrEmpty(value) || value == "solid") return OfficeStrokeDashStyle.Solid;
        bool dot = value!.IndexOf("dot", StringComparison.OrdinalIgnoreCase) >= 0;
        bool dash = value.IndexOf("dash", StringComparison.OrdinalIgnoreCase) >= 0;
        return dot && dash ? OfficeStrokeDashStyle.DashDot : dot ? OfficeStrokeDashStyle.Dot : dash ? OfficeStrokeDashStyle.Dash : OfficeStrokeDashStyle.Solid;
    }

    private static OfficeXmlNode ReadColorScheme(WordDocument document) {
        OfficeXmlNode theme = WordPackageView.For(document).Main?.FirstPart(WordPackageView.ThemeRelationshipType)?.RootNamed(WordXml.A, "theme") ?? default;
        return theme.Child(WordXml.A, "themeElements").Child(WordXml.A, "clrScheme");
    }

    private static (double X, double Y) ParseVmlPoint(string? value) {
        string[] parts = (value ?? string.Empty).Split(',');
        return parts.Length == 2 ? (ParseVmlLength(parts[0]), ParseVmlLength(parts[1])) : (0D, 0D);
    }

    // A VML length without a unit is in points here, as Word writes line ends and polyline points.
    private static double ParseVmlLength(string text) {
        string value = text.Trim();
        if (value.Length == 0) return 0D;
        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double points)) return points;
        return OfficeLength.TryParse(value, out OfficeLength length) ? length.ToPoints() : 0D;
    }

    private static bool IsOn(string? value) => value is "1" or "true" or "on" or "t";
    private static bool IsOff(string? value) => value is "0" or "false" or "off" or "f";
}
