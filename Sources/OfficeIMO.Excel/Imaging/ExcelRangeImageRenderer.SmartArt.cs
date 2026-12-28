using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    internal static partial class ExcelRangeImageRenderer {
        private const double PixelsPerPoint = 96D / 72D;

        /// <summary>Draws the shapes of a SmartArt diagram in its frame, with room around it for what reaches past the frame.</summary>
        private static DrawingObjectScene CreateSmartArtDrawing(ExcelVisualDrawingObject frame, ExcelSmartArtDiagram diagram, double scale,
            Func<string?, double, string?, OfficeFontStyle, double> measureText) {
            double width = Math.Max(1D, frame.Width * scale), height = Math.Max(1D, frame.Height * scale);
            double scaleX = width / diagram.Width, scaleY = height / diagram.Height;
            double left = 0D, top = 0D, right = width, bottom = height;
            var contents = new List<SmartArtContent>(diagram.Shapes.Count * 2);
            foreach (ExcelSmartArtDiagram.Shape shape in diagram.Shapes) {
                double shapeWidth = shape.Width * scaleX, shapeHeight = shape.Height * scaleY;
                OfficeXmlNode properties = shape.Info.Source.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "spPr");
                if (ExcelSmartArtDiagram.CreateGeometry(properties, shapeWidth, shapeHeight, PixelsPerPoint * scale) is not { } geometry) continue;
                double x = shape.X * scaleX, y = shape.Y * scaleY;
                Add(new SmartArtContent(CreateSmartArtShape(shape.Info, geometry, shapeWidth, shapeHeight, scale), 0D, 0D, null,
                    MeasureSmartArtShape(shape.Info, geometry, shapeWidth, shapeHeight, scale)));
                if (shape.Paragraphs.Count > 0) Add(CreateSmartArtText(shape, geometry, shapeWidth, shapeHeight, scale, measureText));

                void Add(SmartArtContent content) {
                    left = Math.Min(left, x + content.Bounds.Left);
                    top = Math.Min(top, y + content.Bounds.Top);
                    right = Math.Max(right, x + content.Bounds.Right);
                    bottom = Math.Max(bottom, y + content.Bounds.Bottom);
                    contents.Add(content with { X = x + content.X, Y = y + content.Y, Frame = content.Frame is { } turn
                        ? new OfficeImageFrameTransform(turn.RotationDegrees, x + turn.CenterX, y + turn.CenterY) : null });
                }
            }
            // A damaged drawing can place a shape anywhere; one far from the frame does not enlarge the picture without end.
            double reach = Math.Max(width, height);
            double offsetX = Math.Min(reach, -left), offsetY = Math.Min(reach, -top);
            var drawing = new OfficeDrawing(offsetX + Math.Min(width + reach, right), offsetY + Math.Min(height + reach, bottom));
            foreach (SmartArtContent content in contents) {
                drawing.AddDrawingForClippedRendering(content.Drawing, offsetX + content.X, offsetY + content.Y, content.Frame is { } turn
                    ? new OfficeImageFrameTransform(turn.RotationDegrees, offsetX + turn.CenterX, offsetY + turn.CenterY) : null);
            }
            return new DrawingObjectScene(drawing, offsetX, offsetY);
        }

        /// <summary>A shape or its text with its place, its rotation and the area it covers, all from the corner of the shape.</summary>
        private readonly record struct SmartArtContent(OfficeDrawing Drawing, double X, double Y, OfficeImageFrameTransform? Frame,
            (double Left, double Top, double Right, double Bottom) Bounds);

        /// <summary>The area a turned shape covers with its lines, arrowheads, glow and shadow.</summary>
        private static (double Left, double Top, double Right, double Bottom) MeasureSmartArtShape(ExcelWorksheetDrawingObjectInfo info,
            OfficePresetGeometry geometry, double width, double height, double scale) {
            double left = 0D, top = 0D, right = width, bottom = height;
            foreach (OfficePresetPart part in geometry.Parts) {
                if (part.Shape.PathCommands.Count == 0) continue;
                var path = OfficePathGeometry.Bounds(part.Shape.PathCommands);
                if (!(path.Left <= path.Right)) continue;
                left = Math.Min(left, path.Left);
                top = Math.Min(top, path.Top);
                right = Math.Max(right, path.Right);
                bottom = Math.Max(bottom, path.Bottom);
            }
            double line = info.StrokeWidth * scale;
            double marker = Math.Max(CreateLineMarker(info.StartArrow, line)?.Width ?? 0D, CreateLineMarker(info.EndArrow, line)?.Width ?? 0D);
            double shadow = info.Shadow is { } cast ? Math.Max(Math.Abs(cast.OffsetX), Math.Abs(cast.OffsetY)) + cast.BlurRadius : 0D;
            double reach = Math.Max(line, marker) + Math.Max(info.Glow?.Radius ?? 0D, shadow) * scale;
            return SmartArtShapeFrame(info, width, height).CreateDestinationTransform()
                .TransformRectangleBounds(left - reach, top - reach, right - left + reach * 2D, bottom - top + reach * 2D);
        }

        private static OfficeImageFrameTransform SmartArtShapeFrame(ExcelWorksheetDrawingObjectInfo info, double width, double height) =>
            new(info.RotationDegrees, width / 2D, height / 2D, info.HorizontalFlip, info.VerticalFlip);

        private static OfficeDrawing CreateSmartArtShape(ExcelWorksheetDrawingObjectInfo info, OfficePresetGeometry geometry, double width, double height, double scale) {
            double frameWidth = Math.Max(width, 0.01D), frameHeight = Math.Max(height, 0.01D);
            var body = new OfficeDrawing(frameWidth, frameHeight);
            OfficeColor? color = ResolveArgb(info.FillColorArgb);
            bool painted = info.Paint is { Kind: OfficeShapeFillKind.Picture or OfficeShapeFillKind.Pattern };
            bool effects = info.Glow != null || info.Shadow != null;
            foreach (OfficePresetPart part in geometry.Parts) {
                bool filled = part.Fill != OfficePresetPartFill.None && part.Shape.Kind != OfficeShapeKind.Line;
                OfficeShape shape = part.Shape.Clone();
                shape.StrokeWidth = 0D;
                if (filled && painted) {
                    if (effects) {
                        // A picture or pattern is not a shape of the drawing, so an unpainted outline of it casts the effects.
                        OfficeShape silhouette = shape.Clone();
                        silhouette.StrokeColor = null;
                        AddEffects(silhouette);
                        body.AddShapeForRendering(silhouette);
                    }
                    AddSmartArtPaint(body, part.Shape, info.Paint!, scale);
                } else if (filled && color.HasValue) {
                    shape.FillColor = part.Tone(color.Value);
                    ApplyGradientFill(shape, info.Paint);
                    AddEffects(shape);
                }
                if (part.Stroked && info.StrokeWidth > 0D && ResolveArgb(info.StrokeColorArgb) is { } stroke) {
                    shape.StrokeColor = stroke;
                    shape.StrokeWidth = info.StrokeWidth * scale;
                    shape.StrokeDashStyle = info.StrokeDashStyle;
                    shape.StrokeLineCap = info.StrokeLineCap;
                    shape.StrokeLineJoin = info.StrokeLineJoin;
                    shape.StrokeStartMarker = CreateLineMarker(info.StartArrow, shape.StrokeWidth);
                    shape.StrokeEndMarker = CreateLineMarker(info.EndArrow, shape.StrokeWidth);
                    if (!shape.FillColor.HasValue) AddEffects(shape);
                }
                if (shape.FillColor.HasValue || shape.StrokeWidth > 0D) body.AddShapeForRendering(shape);
                // The parts of a gradient, picture or pattern differ by black or white laid over them.
                if (filled && part.Fill != OfficePresetPartFill.Normal && (painted || shape.FillGradient != null || shape.FillRadialGradient != null)) {
                    OfficeShape veil = part.Shape.Clone();
                    veil.StrokeWidth = 0D;
                    veil.FillColor = part.Veil;
                    body.AddShapeForRendering(veil);
                }
            }
            OfficeImageFrameTransform frame = SmartArtShapeFrame(info, width, height);
            if (!frame.HasTransform || body.Elements.Count == 0) return body;
            var turned = new OfficeDrawing(frameWidth, frameHeight);
            turned.AddDrawingForClippedRendering(body, 0D, 0D, frame);
            return turned;

            // The first painted part casts the glow and shadow of the whole shape.
            void AddEffects(OfficeShape shape) {
                if (!effects) return;
                shape.Glow = ScaleGlow(info.Glow, scale);
                shape.Shadow = ScaleShadow(info.Shadow, scale);
                effects = false;
            }
        }

        /// <summary>Fills a shape with a picture or pattern. The path of a freeform shape can leave the frame, and the fill goes with it.</summary>
        private static void AddSmartArtPaint(OfficeDrawing body, OfficeShape shape, OfficeShapeFill paint, double scale) {
            if (!OfficeSvgDrawingReader.TryCreateShapeClipPath(shape, out OfficeClipPath? clip) || clip == null) return;
            double left = 0D, top = 0D;
            if (shape.PathCommands.Count > 0) {
                // The clip starts at the corner of its path, which can lie inside or outside the frame.
                left = double.MaxValue;
                top = double.MaxValue;
                foreach (OfficePathCommand command in shape.PathCommands) {
                    if (command.Kind == OfficePathCommandKind.Close) continue;
                    Include(command.Point);
                    if (command.Kind is OfficePathCommandKind.QuadraticBezierTo or OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint1);
                    if (command.Kind == OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint2);
                }
            }
            double areaLeft = Math.Min(0D, left), areaTop = Math.Min(0D, top);
            OfficeShape area = OfficeShape.Rectangle(Math.Max(shape.Width, left + clip.Width) - areaLeft, Math.Max(shape.Height, top + clip.Height) - areaTop);
            var surface = new OfficeDrawing(area.Width, area.Height);
            AddClippedPaint(surface, area, paint, 0D, 0D, scale, new OfficeImageFrameTransform(0D, area.Width / 2D, area.Height / 2D));
            body.AddClippedDrawingForRendering(surface, left, top, clip, areaLeft - left, areaTop - top);

            void Include(OfficePoint point) {
                left = Math.Min(left, point.X);
                top = Math.Min(top, point.Y);
            }
        }

        private static SmartArtContent CreateSmartArtText(ExcelSmartArtDiagram.Shape shape, OfficePresetGeometry geometry,
            double width, double height, double scale,
            Func<string?, double, string?, OfficeFontStyle, double> measureText) {
            ExcelWorksheetDrawingObjectInfo info = shape.Info;
            var area = geometry.TextArea;
            if (area.Width <= 0.001D || area.Height <= 0.001D) area = (0D, 0D, width, height);
            // The text area turns over with its shape; the text itself does not.
            if (info.HorizontalFlip) area.X = width - area.X - area.Width;
            if (info.VerticalFlip) area.Y = height - area.Y - area.Height;
            double left = area.X + ClampTextInset(info.TextInsetLeft * scale, area.Width / 2D), right = area.X + area.Width - ClampTextInset(info.TextInsetRight * scale, area.Width / 2D);
            double top = area.Y + ClampTextInset(info.TextInsetTop * scale, area.Height / 2D), bottom = area.Y + area.Height - ClampTextInset(info.TextInsetBottom * scale, area.Height / 2D);
            double centerX = (left + right) / 2D, centerY = (top + bottom) / 2D;
            double turn = info.TextOrientation switch {
                ExcelDrawingTextOrientation.Vertical => 90D,
                ExcelDrawingTextOrientation.Vertical270 => 270D,
                _ => 0D
            };
            double textWidth = Math.Max(1D, turn == 0D ? right - left : bottom - top), textHeight = Math.Max(1D, turn == 0D ? bottom - top : right - left);
            List<OfficeRichTextParagraph> paragraphs = shape.Paragraphs.Select(paragraph => paragraph.ToRichText(PixelsPerPoint * scale)).ToList();
            // Text that is too tall shrinks when its shape asks for that. Other text keeps its anchor and shows past its frame, as Office draws it.
            var layout = OfficeDrawingTextLayout.CreateParagraphs(paragraphs, textWidth, double.MaxValue, measureText, info.TextWrap);
            // A stored scale is the size Office drew the text in, so that text is not fitted again.
            bool shrinks = info.TextShrinkToFit && ExcelSmartArtParagraph.ReadStoredFontScale(info.Source) == null;
            double shownHeight = shrinks ? textHeight : Math.Max(textHeight, layout.Height + 0.01D);
            double offset = info.TextVerticalAlignment switch {
                OfficeTextVerticalAlignment.Center => (textHeight - shownHeight) / 2D,
                OfficeTextVerticalAlignment.Bottom => textHeight - shownHeight,
                _ => 0D
            };
            var text = new OfficeDrawing(textWidth, shownHeight);
            text.AddRichTextParagraphsCore(paragraphs, 0D, 0D, textWidth, shownHeight, info.TextVerticalAlignment, info.TextWrap,
                padding: null, shrinks);
            // Text that does not wrap can be wider than its frame on either side.
            double overhang = Math.Max(0D, layout.Width - textWidth);
            double boxX = turn == 0D ? left : centerX - textWidth / 2D, boxY = (turn == 0D ? top : centerY - textHeight / 2D) + offset;
            var box = new OfficeImageFrameTransform(turn, centerX, centerY).CreateDestinationTransform()
                .TransformRectangleBounds(boxX - overhang, boxY, textWidth + overhang * 2D, shownHeight);
            var frame = new OfficeImageFrameTransform(info.RotationDegrees, width / 2D, height / 2D);
            var bounds = frame.CreateDestinationTransform().TransformRectangleBounds(box.Left, box.Top, box.Right - box.Left, box.Bottom - box.Top);
            if (turn != 0D) {
                var turned = new OfficeDrawing(Math.Max(width, 0.01D), Math.Max(height, 0.01D));
                turned.AddDrawingForClippedRendering(text, boxX, boxY, new OfficeImageFrameTransform(turn, centerX, centerY));
                return new SmartArtContent(turned, 0D, 0D, frame.HasRotation ? frame : null, bounds);
            }
            return new SmartArtContent(text, boxX, boxY, frame.HasRotation ? frame : null, bounds);
        }
    }
}
