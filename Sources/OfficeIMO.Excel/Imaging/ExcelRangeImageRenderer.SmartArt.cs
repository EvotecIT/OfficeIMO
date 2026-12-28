using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    internal static partial class ExcelRangeImageRenderer {
        private const double PixelsPerPoint = 96D / 72D;

        /// <summary>Draws the shapes of a SmartArt diagram in its frame, with room around it for the lines at its edges.</summary>
        private static DrawingObjectScene CreateSmartArtDrawing(ExcelVisualDrawingObject frame, ExcelSmartArtDiagram diagram, double scale,
            Func<string?, double, string?, OfficeFontStyle, double> measureText) {
            double width = Math.Max(1D, frame.Width * scale), height = Math.Max(1D, frame.Height * scale);
            double scaleX = width / diagram.Width, scaleY = height / diagram.Height;
            double margin = diagram.Shapes.Max(shape => Reach(shape.Info));
            var drawing = new OfficeDrawing(width + margin * 2D, height + margin * 2D);
            foreach (ExcelSmartArtDiagram.Shape shape in diagram.Shapes) {
                double shapeWidth = shape.Width * scaleX, shapeHeight = shape.Height * scaleY;
                OfficeXmlNode properties = shape.Info.Source.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "spPr");
                if (ExcelSmartArtDiagram.CreateGeometry(properties, shapeWidth, shapeHeight, PixelsPerPoint * scale) is not { } geometry) continue;
                double x = margin + shape.X * scaleX, y = margin + shape.Y * scaleY;
                drawing.AddDrawingForClippedRendering(CreateSmartArtShape(shape.Info, geometry, shapeWidth, shapeHeight, scale), x, y, null);
                if (shape.Paragraphs.Count > 0) AddSmartArtText(drawing, shape, geometry, x, y, shapeWidth, shapeHeight, scale, measureText);
            }
            return new DrawingObjectScene(drawing, margin, margin);

            double Reach(ExcelWorksheetDrawingObjectInfo info) {
                double line = info.StrokeWidth * scale;
                double marker = Math.Max(CreateLineMarker(info.StartArrow, line)?.Width ?? 0D, CreateLineMarker(info.EndArrow, line)?.Width ?? 0D);
                double shadow = info.Shadow is { } cast ? Math.Max(Math.Abs(cast.OffsetX), Math.Abs(cast.OffsetY)) + cast.BlurRadius : 0D;
                return Math.Max(line, marker) + Math.Max(info.Glow?.Radius ?? 0D, shadow) * scale;
            }
        }

        private static OfficeDrawing CreateSmartArtShape(ExcelWorksheetDrawingObjectInfo info, OfficePresetGeometry geometry, double width, double height, double scale) {
            double frameWidth = Math.Max(width, 0.01D), frameHeight = Math.Max(height, 0.01D);
            var body = new OfficeDrawing(frameWidth, frameHeight);
            OfficeColor? color = ResolveArgb(info.FillColorArgb);
            bool painted = info.Paint is { Kind: OfficeShapeFillKind.Picture or OfficeShapeFillKind.Pattern };
            bool effects = true;
            foreach (OfficePresetPart part in geometry.Parts) {
                bool filled = part.Fill != OfficePresetPartFill.None && part.Shape.Kind != OfficeShapeKind.Line;
                OfficeShape shape = part.Shape.Clone();
                shape.StrokeWidth = 0D;
                if (filled && painted) {
                    AddClippedPaint(body, part.Shape, info.Paint!, 0D, 0D, scale,
                        new OfficeImageFrameTransform(0D, frameWidth / 2D, frameHeight / 2D));
                } else if (filled && color.HasValue) {
                    shape.FillColor = part.Tone(color.Value);
                    ApplyGradientFill(shape, info.Paint);
                    if (effects) {
                        shape.Glow = ScaleGlow(info.Glow, scale);
                        shape.Shadow = ScaleShadow(info.Shadow, scale);
                        effects = false;
                    }
                }
                if (part.Stroked && info.StrokeWidth > 0D && ResolveArgb(info.StrokeColorArgb) is { } stroke) {
                    shape.StrokeColor = stroke;
                    shape.StrokeWidth = info.StrokeWidth * scale;
                    shape.StrokeDashStyle = info.StrokeDashStyle;
                    shape.StrokeLineCap = info.StrokeLineCap;
                    shape.StrokeLineJoin = info.StrokeLineJoin;
                    shape.StrokeStartMarker = CreateLineMarker(info.StartArrow, shape.StrokeWidth);
                    shape.StrokeEndMarker = CreateLineMarker(info.EndArrow, shape.StrokeWidth);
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
            var frame = new OfficeImageFrameTransform(info.RotationDegrees, width / 2D, height / 2D, info.HorizontalFlip, info.VerticalFlip);
            if (!frame.HasTransform || body.Elements.Count == 0) return body;
            var turned = new OfficeDrawing(frameWidth, frameHeight);
            turned.AddDrawingForClippedRendering(body, 0D, 0D, frame);
            return turned;
        }

        private static void AddSmartArtText(OfficeDrawing drawing, ExcelSmartArtDiagram.Shape shape, OfficePresetGeometry geometry,
            double x, double y, double width, double height, double scale,
            Func<string?, double, string?, OfficeFontStyle, double> measureText) {
            ExcelWorksheetDrawingObjectInfo info = shape.Info;
            var area = geometry.TextArea;
            if (area.Width <= 0.001D || area.Height <= 0.001D) area = (0D, 0D, width, height);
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
            // Text that is too tall keeps its anchor and shows past its frame, as Office draws it.
            double needed = OfficeDrawingTextLayout.CreateParagraphs(paragraphs, textWidth, double.MaxValue, measureText, info.TextWrap).Height + 0.01D;
            double shownHeight = Math.Max(textHeight, needed);
            double offset = info.TextVerticalAlignment switch {
                OfficeTextVerticalAlignment.Center => (textHeight - shownHeight) / 2D,
                OfficeTextVerticalAlignment.Bottom => textHeight - shownHeight,
                _ => 0D
            };
            var text = new OfficeDrawing(textWidth, shownHeight);
            text.AddRichTextParagraphs(paragraphs, 0D, 0D, textWidth, shownHeight, info.TextVerticalAlignment, info.TextWrap);
            if (turn != 0D) {
                var turned = new OfficeDrawing(Math.Max(width, 0.01D), Math.Max(height, 0.01D));
                turned.AddDrawingForClippedRendering(text, centerX - textWidth / 2D, centerY - textHeight / 2D + offset,
                    new OfficeImageFrameTransform(turn, centerX, centerY));
                text = turned;
                left = 0D;
                top = 0D;
                offset = 0D;
            }
            drawing.AddDrawingForClippedRendering(text, x + left, y + top + offset,
                info.RotationDegrees == 0D ? null : new OfficeImageFrameTransform(info.RotationDegrees, x + width / 2D, y + height / 2D));
        }
    }
}
