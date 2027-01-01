using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        /// <summary>
        /// Draws the outline of a shape with its fill, line and effects around its frame of the given size, turned and mirrored.
        /// Images and PDF both place the result at the upper left corner of the frame. Content can lie beyond the frame.
        /// </summary>
        /// <param name="shape">The shape, text box, connector or picture.</param>
        /// <param name="width">Width of the frame in points.</param>
        /// <param name="height">Height of the frame in points.</param>
        /// <param name="context">Surroundings of the shape.</param>
        /// <param name="reason">Why the outline is not drawn, when the result is null.</param>
        /// <param name="picture">What fills the outline over the fill of the shape, for pictures.</param>
        /// <param name="text">The placed text, which casts a shadow too when the fill of the shape lets it through.</param>
        /// <param name="placed">What the shape turns with, when that is not the shape itself.</param>
        /// <param name="drawn">What to draw. The body alone is not turned or mirrored.</param>
        internal static OfficeDrawing? CreateShapeDrawing(PowerPointShape shape, double width, double height, PowerPointShapePaintContext context,
            out string? reason, OfficeDrawing? picture = null, OfficeDrawing? text = null, PowerPointShape? placed = null, PowerPointDrawnPart drawn = PowerPointDrawnPart.All) {
            if (!TryCreateShapeGeometry(shape, width, height, context, out OfficePresetGeometry? geometry, out reason)) return null;

            double frameWidth = Math.Max(width, 0.01D), frameHeight = Math.Max(height, 0.01D);
            ShapeFill fill = geometry!.Parts.Any(part => part.Fill != OfficePresetPartFill.None) ? ResolveShapeFill(shape, geometry, frameWidth, frameHeight, context) : default;
            var body = new OfficeDrawing(frameWidth, frameHeight);
            bool translucentPicture = picture != null && ResolvePictureOpacity(PictureBlip((PowerPointImage)shape)) < 1D;
            // A picture of the body holds the line only when soft edges fade it. Otherwise the shape draws its own line over the picture,
            // and the line only throws its inner shadow into it.
            bool ownLine = drawn == PowerPointDrawnPart.Body && (shape.EffectsForExport(out _).Child(D, "softEdge").Int64Attribute("rad") ?? 0L) <= 0L;
            OfficeDrawing lines = ownLine ? new OfficeDrawing(frameWidth, frameHeight) : body;
            foreach (OfficePresetPart part in geometry.Parts) {
                OfficeClipPath? clip = null;
                bool filled = part.Fill != OfficePresetPartFill.None && part.Shape.Kind != OfficeShapeKind.Line;
                if (filled && (fill.Painted != null || picture != null) && !OfficeSvgDrawingReader.TryCreateShapeClipPath(part.Shape, out clip)) clip = null;
                OfficeShape vector = part.Shape.Clone();
                vector.StrokeWidth = 0D;
                if (filled) ApplyVectorFill(vector, part, fill);
                if (clip != null) {
                    // The parts of a picture or pattern fill differ by black or white laid over them, or mixed into them where they let something through.
                    bool toned = part.Fill != OfficePresetPartFill.Normal, veiled = false;
                    if (HasPaint(vector)) body.AddShapeForRendering(vector);
                    Paint(fill.Painted, fill.IsPaintedTranslucent || picture != null);
                    Paint(picture, translucentPicture);
                    vector = part.Shape.Clone();
                    vector.StrokeWidth = 0D;
                    if (veiled) vector.FillColor = part.Veil;

                    void Paint(OfficeDrawing? painted, bool translucent) {
                        if (painted == null) return;
                        OfficeDrawing? mixed = toned ? ToneTransparentPicture(painted, part, translucent, context.CancellationToken) : null;
                        veiled = toned && mixed == null;
                        body.AddClippedDrawingForRendering(mixed ?? painted, 0D, 0D, clip, 0D, 0D);
                    }
                }
                if (ownLine && HasPaint(vector)) body.AddShapeForRendering(vector);
                if (ownLine) (vector = part.Shape.Clone()).StrokeWidth = 0D;
                if (part.Stroked && picture == null) ApplyShapeLine(vector, shape, frameWidth, frameHeight, context);
                if (ownLine ? HasLine(vector) : HasPaint(vector)) lines.AddShapeForRendering(vector);
            }
            if (picture != null) AddPictureLine(lines, shape, frameWidth, frameHeight, context);

            OfficeBevel? bevel = ResolveBevel(shape, context);
            // The preview of an embedded object turns with the frame of the object.
            placed ??= shape;
            var turn = new OfficeImageFrameTransform(placed.Rotation ?? 0D, width / 2D, height / 2D, placed.HorizontalFlip == true, placed.VerticalFlip == true);
            OfficeImageFrameTransform frame = drawn == PowerPointDrawnPart.Body ? default : turn;
            OfficeXmlNode effects = shape.EffectsForExport(out OfficeXmlNode placeholder);
            var result = new OfficeDrawing(frameWidth, frameHeight);
            if (bevel != null && body.Elements.Count > 0 && drawn != PowerPointDrawnPart.EffectsBelow) {
                // The light stays above the slide when the shape is turned.
                var turned = new OfficeDrawing(frameWidth, frameHeight);
                turned.AddDrawingForClippedRendering(body, 0D, 0D, frame.HasTransform ? frame : null);
                body = new OfficeDrawing(frameWidth, frameHeight);
                OfficeDrawingEffects.AddBeveled(body, turned, bevel,
                    new OfficeRasterImageFallbackCodec(context.ImageCodec, context.Diagnostics, "PowerPoint slide"), context.Diagnostics, "PowerPoint slide", context.CancellationToken,
                    // A body that is turned later is lit as it lies then.
                    drawn == PowerPointDrawnPart.Body && turn.HasTransform ? turn.CreateDestinationTransform() : null);
            } else if (picture == null && body.Elements.Count == 1 && body.Elements[0] is OfficeDrawingShape { Shape: var only }) {
                if (frame.HasTransform) only.Transform = frame.CreateDestinationTransform();
                if (drawn == PowerPointDrawnPart.All && TryApplyShapeEffects(only, effects, placeholder, shape, context)) {
                    result.AddShapeForRendering(only);
                    return result;
                }
            } else if (frame.HasTransform && body.Elements.Count > 0) {
                var turned = new OfficeDrawing(frameWidth, frameHeight);
                turned.AddDrawingForClippedRendering(body, 0D, 0D, frame);
                body = turned;
            }

            bool textCastsEffects = text != null && picture == null && fill.IsTranslucent;
            if (body.Elements.Count > 0 || lines.Elements.Count > 0 || textCastsEffects)
                AddDrawingEffects(result, body, textCastsEffects ? text : null, effects, placeholder, shape, width, height, frame.RotationDegrees, context, drawn, ownLine ? lines : null);
            return result;

            static bool HasPaint(OfficeShape candidate) => candidate.FillColor.HasValue || candidate.FillGradient != null || candidate.FillRadialGradient != null || HasLine(candidate);
        }

        /// <summary>Draws the line of a picture. It lies around the picture, not half over it as the line of a shape does.</summary>
        private static void AddPictureLine(OfficeDrawing body, PowerPointShape shape, double width, double height, PowerPointShapePaintContext context) {
            OfficeShape measured = OfficeShape.Rectangle(width, height);
            measured.StrokeWidth = 0D;
            ApplyShapeLine(measured, shape, width, height, context);
            double grow = measured.StrokeWidth;
            if (!HasLine(measured) || !TryCreateShapeGeometry(shape, width + grow, height + grow, context, out OfficePresetGeometry? around, out _)) return;
            foreach (OfficePresetPart part in around!.Parts) {
                if (!part.Stroked) continue;
                OfficeShape line = part.Shape.Clone();
                line.StrokeWidth = 0D;
                // What cannot be drawn was reported when the line was measured.
                ApplyShapeLine(line, shape, width + grow, height + grow, new PowerPointShapePaintContext(new List<OfficeDiagnostic>(), context.ReadImage));
                line.Transform = OfficeTransform.Translate(-grow / 2D, -grow / 2D);
                body.AddShapeForRendering(line);
            }
        }

        private static bool HasLine(OfficeShape shape) =>
            shape.StrokeWidth > 0D && (shape.StrokeColor.HasValue || shape.StrokeGradient != null || shape.StrokeRadialGradient != null);

        /// <summary>The outline a shape shows in a frame of the given size in points, or false when it can't be drawn.</summary>
        internal static bool TryCreateShapeGeometry(PowerPointShape shape, double width, double height, out OfficePresetGeometry? geometry, double scaleX = 1D, double scaleY = 1D) =>
            TryCreateShapeGeometry(shape, width, height, new PowerPointShapePaintContext(new List<OfficeDiagnostic>(), _ => null) { ScaleX = scaleX, ScaleY = scaleY }, out geometry, out _);

        /// <summary>Draws the fill of a shape, or a picture, over its whole frame, without its outline, or returns null when it shows none.</summary>
        internal static OfficeDrawing? CreateFillDrawing(PowerPointShape shape, double width, double height, Func<PowerPointPartRef, byte[]?> readImage) {
            if (!(width > 0D && height > 0D) || !OfficeShapePresets.TryCreateGeometry("rect", width, height, null, out OfficePresetGeometry? frame)) return null;
            var context = new PowerPointShapePaintContext(new List<OfficeDiagnostic>(), readImage);
            if (shape is PowerPointImage) return CreatePictureFill(shape.XmlElement.Child(Pml, "blipFill"), shape.OwnerPartRef, shape, (0D, 0D, width, height), context);
            ShapeFill fill = ResolveShapeFill(shape, frame!, width, height, context);
            if (fill.Painted != null || fill.IsEmpty) return fill.Painted;
            OfficeShape area = OfficeShape.Rectangle(width, height);
            area.StrokeWidth = 0D;
            ApplyVectorFill(area, frame!.Parts[0], fill);
            return new OfficeDrawing(width, height).AddShape(area, 0D, 0D);
        }

        /// <summary>A square PNG of a pattern fill at one pixel for each point, which continues the pattern of the slide when it is repeated from the corner of the shape.</summary>
        internal static byte[] CreatePatternTile(PowerPointShape shape, OfficeXmlNode fill, OfficeXmlNode placeholder, int size) {
            OfficePresetPatternType pattern = ResolvePattern(fill, placeholder, shape, out OfficeColor foreground, out OfficeColor background);
            int startX = 0, startY = 0;
            if (!shape.XmlElement.Parent.Is(Pml, "grpSp") && shape.TryGetExportBoundsPoints(out double left, out double top, out _, out _)) {
                startX = Phase(left);
                startY = Phase(top);
            }
            var image = new OfficeRasterImage(size, size);
            for (int y = 0; y < size; y++)
                for (int x = 0; x < size; x++)
                    image.SetPixel(x, y, OfficePresetPatterns.IsForeground(pattern, startX + x, startY + y) ? foreground : background);
            return OfficePngWriter.Encode(image, new OfficePngEncodeOptions { DpiX = 72D, DpiY = 72D });

            static int Phase(double position) => (int)(((long)Math.Round(position) % 8 + 8) % 8);
        }

        private static OfficePresetPatternType ResolvePattern(OfficeXmlNode fill, OfficeXmlNode placeholder, PowerPointShape shape, out OfficeColor foreground, out OfficeColor background) {
            foreground = shape.ResolveExportColor(fill.Child(D, "fgClr"), placeholder) ?? OfficeColor.Black;
            background = shape.ResolveExportColor(fill.Child(D, "bgClr"), placeholder) ?? OfficeColor.White;
            return PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(fill.Attribute("prst") ?? "pct5", out OfficePresetPatternType pattern)
                ? pattern : OfficePresetPatternType.Percent5;
        }

        /// <summary>The preset or custom outline of a shape, with the parts it is made of and the area of its text.</summary>
        private static bool TryCreateShapeGeometry(PowerPointShape shape, double width, double height, PowerPointShapePaintContext context,
            out OfficePresetGeometry? geometry, out string? reason) {
            geometry = null;
            reason = null;
            OfficeXmlNode properties = shape.GeometryPropertiesForExport();
            OfficeXmlNode custom = properties.Child(D, "custGeom");
            if (!custom.IsNone) {
                if (width > 0D && height > 0D && OfficeDrawingGeometryReader.TryCreateCustomGeometry(custom, width, height, context.ScaleX, context.ScaleY, out geometry)) return true;
                reason = "its custom geometry has paths, guides or formulas that are not supported";
                return false;
            }

            string? preset = properties.Child(D, "prstGeom").Attribute("prst");
            if (string.IsNullOrEmpty(preset)) preset = shape is PowerPointConnector ? "line" : "rect";
            // A bent or curved connector between aligned ends has no extent on one axis and is a straight line.
            if ((width <= 0D || height <= 0D) && preset!.Contains("Connector")) preset = "line";
            if (OfficeShapePresets.TryCreateGeometry(preset, width, height, OfficeDrawingGeometryReader.ReadAdjustmentValues(properties.Child(D, "prstGeom").Child(D, "avLst")),
                    out geometry, context.ScaleX, context.ScaleY)) return true;
            if (shape is PowerPointTextBox or PowerPointImage && width > 0D && height > 0D) {
                AddUnsupportedShapeDiagnostic(context.Diagnostics, shape, "Rendered a rectangular frame because the PowerPoint preset geometry '" + preset + "' is not supported.",
                    OfficeConversionLossKind.Approximation);
                return OfficeShapePresets.TryCreateGeometry("rect", width, height, null, out geometry);
            }
            reason = "its preset geometry '" + preset + "' is not supported";
            return false;
        }

        /// <summary>Where the text of a shape goes in its frame, before the text is turned with the shape.</summary>
        private static (double X, double Y, double Width, double Height) ResolveTextArea(PowerPointShape shape, double width, double height, double scaleX, double scaleY,
            out bool singleLine) {
            var context = new PowerPointShapePaintContext(new List<OfficeDiagnostic>(), _ => null) { ScaleX = scaleX, ScaleY = scaleY };
            singleLine = false;
            if (!TryCreateShapeGeometry(shape, width, height, context, out OfficePresetGeometry? geometry, out _)) return (0D, 0D, width, height);
            var area = geometry!.TextArea;
            if (area.Width > 0.001D && area.Height > 0.001D) return area;
            // Where the outline leaves no room for text, such as the shaft of an arrow set to zero, PowerPoint uses the whole frame.
            // It does not wrap the text when only the width is missing.
            singleLine = area.Height > 0.001D;
            return (0D, 0D, width, height);
        }

        private static void ApplyVectorFill(OfficeShape target, OfficePresetPart part, ShapeFill fill) {
            if (fill.Color is not { } color) return;
            target.FillColor = part.Tone(color);
            target.FillGradient = fill.Linear;
            target.FillRadialGradient = fill.Radial;
            if (part.Fill == OfficePresetPartFill.Normal || fill.Stops is not { } stops) return;
            List<OfficeGradientStop> toned = stops.Select(stop => new OfficeGradientStop(stop.Offset, part.Tone(stop.Color))).ToList();
            if (fill.Linear is { } linear) target.FillGradient = OfficeLinearGradient.CreateImported(linear.StartX, linear.StartY, linear.EndX, linear.EndY, toned);
            if (fill.Radial is { } radial) target.FillRadialGradient = new OfficeRadialGradient(radial.StartX, radial.StartY, radial.StartRadius, radial.EndX, radial.EndY, radial.EndRadius, toned);
        }

        private static void ApplyShapeLine(OfficeShape target, PowerPointShape source, double width, double height, PowerPointShapePaintContext context) {
            OfficeXmlNode paint = source.OutlinePaintForExport(out OfficeXmlNode placeholder);
            OfficeXmlNode gradient = paint.Child(D, "gradFill");
            if (gradient.IsNone) {
                OfficeColor? color = source.ResolveOutlineColorForExport();
                if (color is not { A: > 0 }) {
                    if (!paint.Child(D, "pattFill").IsNone)
                        AddUnsupportedShapeDiagnostic(context.Diagnostics, source, "Skipped a PowerPoint pattern line that is not supported by the shared Drawing renderer.");
                    return;
                }
                target.StrokeColor = color;
            } else {
                ShapeFill line = ResolveGradient(gradient, placeholder, source, (0D, 0D, width, height), width, height, context, rasterPaths: false);
                if (line.Stops == null) {
                    AddUnsupportedShapeDiagnostic(context.Diagnostics, source, "Skipped a PowerPoint gradient line without usable colors.");
                    return;
                }
                target.StrokeColor = line.Color;
                target.StrokeGradient = line.Linear;
                target.StrokeRadialGradient = line.Radial;
            }

            List<OfficeXmlNode> outlines = source.OutlinesForExport().ToList();
            // A group stretches the shape but not the width of its line.
            target.StrokeWidth = ResolveOutlineWidth(outlines);
            ApplyStrokeLineCapAndJoin(target, outlines);
            ApplyStrokeDash(target, source, outlines, context.Diagnostics);
            ApplyLineMarkers(target, outlines);
            if (outlines.Select(outline => outline.Attribute("cmpd")).FirstOrDefault(value => value != null) is not (null or "sng"))
                AddUnsupportedShapeDiagnostic(context.Diagnostics, source, "Rendered a PowerPoint compound line as one solid line.", OfficeConversionLossKind.Approximation);
        }

        /// <summary>The fill of a shape: a color or gradient of its outline, or a drawing as large as the frame that shows inside the outline.</summary>
        private struct ShapeFill {
            internal OfficeColor? Color;
            internal OfficeLinearGradient? Linear;
            internal OfficeRadialGradient? Radial;
            internal IReadOnlyList<OfficeGradientStop>? Stops;
            internal OfficeDrawing? Painted;
            internal bool IsPaintedTranslucent;

            internal bool IsEmpty => Color == null && Painted == null;

            /// <summary>Whether the text shows in the shadow of its shape.</summary>
            internal bool IsTranslucent => IsPaintedTranslucent || Painted == null && Color is not { A: 255 } || Stops?.Any(stop => stop.Color.A < 255) == true;
        }

        private static ShapeFill ResolveShapeFill(PowerPointShape shape, OfficePresetGeometry geometry, double width, double height, PowerPointShapePaintContext context) {
            OfficeXmlNode fill = shape.FillForExport(out PowerPointPartRef owner, out OfficeXmlNode group, out OfficeXmlNode placeholder);
            if (fill.IsNone || fill.Is(D, "noFill")) return default;

            // The members of a group that take its fill show their part of one fill over the whole group.
            var area = (X: 0D, Y: 0D, Width: width, Height: height);
            if (!group.IsNone && !fill.Is(D, "solidFill")) area = ResolveGroupFillArea(shape, group, width, height);
            // A picture or pattern also fills what reaches beyond the frame, such as the tail of a callout.
            var reach = OfficePathGeometry.Reach(width, height, geometry.Parts.Select(part => part.Shape));
            if (group.IsNone && fill.Is(D, "blipFill")) area = (reach.Left, reach.Top, reach.Right - reach.Left, reach.Bottom - reach.Top);
            ShapeFill result = default;
            switch (fill.LocalName) {
                case "solidFill":
                    if (shape.ResolveFillColorForExport() is { A: > 0 } color) result.Color = color;
                    return result;
                case "gradFill":
                    result = ResolveGradient(fill, placeholder, shape, area, width, height, context, rasterPaths: true);
                    if (result.IsEmpty) AddUnsupportedShapeDiagnostic(context.Diagnostics, shape, "Skipped a PowerPoint shape gradient without usable colors.");
                    return result;
                case "pattFill":
                    result.Painted = CreatePatternFill(fill, placeholder, shape, reach, width, height, context, out result.IsPaintedTranslucent);
                    return result;
                case "blipFill":
                    if (CreatePictureFill(fill, owner, shape, area, context) is { } picture) result.Painted = Place(picture, area, width, height);
                    result.IsPaintedTranslucent = ResolvePictureOpacity(fill.Child(D, "blip")) < 1D;
                    return result;
                default:
                    AddUnsupportedShapeDiagnostic(context.Diagnostics, shape, "Skipped a PowerPoint group fill because the group has no fill.", OfficeConversionLossKind.None);
                    return result;
            }
        }

        private static OfficeDrawing Place(OfficeDrawing content, (double X, double Y, double Width, double Height) area, double width, double height) {
            if (area.X == 0D && area.Y == 0D && area.Width == width && area.Height == height) return content;
            return new OfficeDrawing(width, height).AddDrawingForClippedRendering(content, area.X, area.Y, null);
        }

        /// <summary>The frame of a group in the coordinates of one of its members.</summary>
        private static (double X, double Y, double Width, double Height) ResolveGroupFillArea(PowerPointShape shape, OfficeXmlNode group, double width, double height) {
            var area = (X: 0D, Y: 0D, Width: width, Height: height);
            if (!shape.TryGetExportBoundsPoints(out double x, out double y, out double ownWidth, out double ownHeight) || ownWidth <= 0D || ownHeight <= 0D) return area;
            double groupWidth = 0D, groupHeight = 0D;
            for (OfficeXmlNode node = shape.XmlElement.Parent; !node.IsNone; node = node.Parent) {
                if (!node.Is(Pml, "grpSp")) continue;
                OfficeXmlNode transform = PowerPointGroupGeometry.FindTransform(node);
                if (!PowerPointGroupGeometry.TryGetChildMapping(transform, out var map)) return area;
                (x, y, ownWidth, ownHeight) = (x * map.ScaleX + map.OffsetX, y * map.ScaleY + map.OffsetY, ownWidth * map.ScaleX, ownHeight * map.ScaleY);
                (groupWidth, groupHeight) = (map.Width, map.Height);
                if (node == group) break;
                if (!PowerPointGroupGeometry.TryGetOrigin(transform, out double left, out double top)) return area;
                x += left;
                y += top;
            }
            if (!(groupWidth > 0D && groupHeight > 0D)) return area;
            double scaleX = width / ownWidth, scaleY = height / ownHeight;
            return (-x * scaleX, -y * scaleY, groupWidth * scaleX, groupHeight * scaleY);
        }

        /// <summary>Draws the 8 by 8 pixel tiles of a pattern at one pixel for each point, aligned to the slide as PowerPoint does.</summary>
        private static OfficeDrawing? CreatePatternFill(OfficeXmlNode fill, OfficeXmlNode placeholder, PowerPointShape shape,
            (double Left, double Top, double Right, double Bottom) reach, double width, double height, PowerPointShapePaintContext context, out bool translucent) {
            OfficePresetPatternType pattern = ResolvePattern(fill, placeholder, shape, out OfficeColor foreground, out OfficeColor background);
            translucent = foreground.A < 255 || background.A < 255;
            double left = Math.Floor(context.X + reach.Left), top = Math.Floor(context.Y + reach.Top);
            double columns = Math.Ceiling(context.X - left + reach.Right), rows = Math.Ceiling(context.Y - top + reach.Bottom);
            if (columns * rows > OfficeBlurredShapeEffect.MaxRasterPixels) {
                AddUnsupportedShapeDiagnostic(context.Diagnostics, shape, "Skipped a PowerPoint pattern fill because the shape is too large.");
                return null;
            }
            var image = new OfficeRasterImage((int)columns, (int)rows);
            int startX = (int)(((long)left % 8 + 8) % 8), startY = (int)(((long)top % 8 + 8) % 8);
            for (int y = 0; y < image.Height; y++)
                for (int x = 0; x < image.Width; x++)
                    image.SetPixel(x, y, OfficePresetPatterns.IsForeground(pattern, startX + x, startY + y) ? foreground : background);
            return new OfficeDrawing(width, height).AddDrawingForClippedRendering(CreateImageDrawing(image.ToBytes(OfficeImageExportFormat.Png), "image/png",
                columns, rows, interpolate: false), left - context.X, top - context.Y, null);
        }

        private static OfficeDrawing CreateImageDrawing(byte[] bytes, string? contentType, double width, double height, bool interpolate = true, double opacity = 1D,
            OfficeImageSourceCrop crop = default, bool flipHorizontal = false, bool flipVertical = false) =>
            new OfficeDrawing(width, height).AddImage(bytes, contentType, new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, width, height), crop, 0D,
                width / 2D, height / 2D, flipHorizontal, flipVertical), new OfficeDrawingImageOptions { Interpolate = interpolate, Opacity = opacity, Decorative = true });

        /// <summary>Draws a picture fill, stretched over the area or repeated in it. The result is relative to the area.</summary>
        private static OfficeDrawing? CreatePictureFill(OfficeXmlNode fill, PowerPointPartRef owner, PowerPointShape shape,
            (double X, double Y, double Width, double Height) area, PowerPointShapePaintContext context) {
            OfficeXmlNode blip = fill.Child(D, "blip");
            byte[]? bytes = null;
            if (blip.Attribute(OfficeXmlNamespaces.Relationships, "embed") is { Length: > 0 } id && owner.TryGetRelationship(id, out PowerPointRelationship relationship)
                && !relationship.TargetPart.IsNone) {
                try {
                    bytes = context.ReadImage(relationship.TargetPart);
                } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException) {
                    bytes = null;
                }
            }
            if (bytes == null || !OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo info) || info.Width <= 0 || info.Height <= 0) {
                AddUnsupportedShapeDiagnostic(context.Diagnostics, shape, "Skipped a PowerPoint picture fill because its image could not be read.");
                return null;
            }

            bytes = RecolorPicture(blip, shape, bytes, context);
            string? contentType = OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo drawn) ? drawn.ContentType : info.ContentType;
            double opacity = ResolvePictureOpacity(blip);
            OfficeXmlNode source = fill.Child(D, "srcRect"), tile = fill.Child(D, "tile");
            OfficeImageSourceCrop crop = OfficeImageSourceCrop.FromClampedFractions(Fraction(source, "l"), Fraction(source, "t"), Fraction(source, "r"), Fraction(source, "b"));
            var result = new OfficeDrawing(area.Width, area.Height);
            if (tile.IsNone) {
                OfficeXmlNode inset = fill.Child(D, "stretch").Child(D, "fillRect");
                double left = Fraction(inset, "l"), top = Fraction(inset, "t"), shareX = 1D - left - Fraction(inset, "r"), shareY = 1D - top - Fraction(inset, "b");
                if (shareX <= 0D || shareY <= 0D) return null;
                return result.AddDrawingForClippedRendering(CreateImageDrawing(bytes, contentType, area.Width * shareX, area.Height * shareY, opacity: opacity, crop: crop),
                    area.Width * left, area.Height * top, null);
            }

            double dpi = fill.Int32Attribute("dpi") ?? 0;
            var tiles = new PowerPointBackgroundTiles(bytes, contentType,
                info.Width * (1D - crop.Left - crop.Right) * 72D / (dpi > 0D ? dpi : info.DpiX) * (tile.Int32Attribute("sx") ?? 100000) / 100000D,
                info.Height * (1D - crop.Top - crop.Bottom) * 72D / (dpi > 0D ? dpi : info.DpiY) * (tile.Int32Attribute("sy") ?? 100000) / 100000D,
                tile.Attribute("algn"), PowerPointUnits.ToPoints(tile.Int64Attribute("tx") ?? 0L), PowerPointUnits.ToPoints(tile.Int64Attribute("ty") ?? 0L));
            if (tiles.Place(area.Width, area.Height) is not { } corners) {
                AddUnsupportedShapeDiagnostic(context.Diagnostics, shape, "Skipped a PowerPoint picture fill because it repeats too many small tiles.");
                return null;
            }
            string flip = tile.Attribute("flip") ?? "none";
            (double firstX, double firstY) = PowerPointBackgroundTiles.Anchor(tiles.Alignment, area.Width - tiles.Width, area.Height - tiles.Height);
            var variants = new OfficeDrawing?[4];
            foreach (OfficePoint corner in corners) {
                bool flipX = flip is "x" or "xy" && IsOdd((corner.X - firstX - tiles.OffsetX) / tiles.Width), flipY = flip is "y" or "xy" && IsOdd((corner.Y - firstY - tiles.OffsetY) / tiles.Height);
                OfficeDrawing single = variants[(flipX ? 1 : 0) + (flipY ? 2 : 0)] ??= CreateImageDrawing(bytes, contentType, tiles.Width, tiles.Height, opacity: opacity,
                    crop: crop, flipHorizontal: flipX, flipVertical: flipY);
                result.AddDrawingForClippedRendering(single, corner.X, corner.Y, null);
            }
            return result;

            static double Fraction(OfficeXmlNode node, string name) => (OfficeDrawingColorTransforms.ParsePercentage(node.Attribute(name)) ?? 0) / 100000D;
            static bool IsOdd(double position) => ((long)Math.Round(position) & 1L) != 0L;
        }

        private static double ResolvePictureOpacity(OfficeXmlNode blip) =>
            Math.Max(0D, Math.Min(1D, (OfficeDrawingColorTransforms.ParsePercentage(blip.Child(D, "alphaModFix").Attribute("amt")) ?? 100000) / 100000D));
    }
}
