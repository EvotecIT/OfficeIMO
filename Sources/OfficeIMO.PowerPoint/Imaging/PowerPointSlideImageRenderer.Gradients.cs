using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        /// <summary>Resolves a gradient over an area, which is the frame of the shape or that of the group whose fill it shows.</summary>
        /// <param name="gradient">The gradient fill.</param>
        /// <param name="placeholder">Style color a theme gradient refers to.</param>
        /// <param name="shape">Shape that shows it.</param>
        /// <param name="area">Area of the gradient in the frame of the shape.</param>
        /// <param name="width">Width of the frame.</param>
        /// <param name="height">Height of the frame.</param>
        /// <param name="context">Surroundings of the shape.</param>
        /// <param name="rasterPaths">Whether a gradient from an inner rectangle may be drawn as an image. A line needs a vector gradient.</param>
        private static ShapeFill ResolveGradient(OfficeXmlNode gradient, OfficeXmlNode placeholder, PowerPointShape shape,
            (double X, double Y, double Width, double Height) area, double width, double height, PowerPointShapePaintContext context, bool rasterPaths) {
            ShapeFill fill = default;
            PowerPointThemeScope scope = PowerPointThemeScope.For(shape.OwnerSlide?.PartRef ?? shape.OwnerPartRef);
            if (!TryResolveGradientStops(gradient, scope.ColorScheme, placeholder, scope.ColorMap, out IReadOnlyList<OfficeGradientStop>? stops)) return fill;

            fill.Color = stops![0].Color;
            fill.Stops = stops;
            bool keepsDirection = gradient.BooleanAttribute("rotWithShape") == false;
            OfficeXmlNode path = gradient.Child(D, "path");
            if (path.IsNone) {
                double angle = (gradient.Child(D, "lin").Int32Attribute("ang") ?? 0) / 60000D;
                var frame = new OfficeImageFrameTransform(shape.Rotation ?? 0D, width / 2D, height / 2D, shape.HorizontalFlip == true, shape.VerticalFlip == true);
                if (keepsDirection && !context.HasTransformedAncestor) {
                    fill.Linear = OfficeLinearGradient.FromTransformedAngle(stops, angle, width, height, frame.CreateDestinationTransform());
                } else {
                    if (keepsDirection) ReportTurnedGradient();
                    fill.Linear = OfficeLinearGradient.FromOfficeAngle(stops, angle, gradient.Child(D, "lin").BooleanAttribute("scaled") == true, area.Width, area.Height);
                }
            } else {
                if (keepsDirection && (context.HasTransformedAncestor || Math.Abs((shape.Rotation ?? 0D) % 180D) > 0.001D)) ReportTurnedGradient();
                OfficeXmlNode focus = path.Child(D, "fillToRect");
                double left = Share("l"), top = Share("t"), right = Share("r"), bottom = Share("b");
                double centerX = Math.Max(0D, Math.Min(1D, (left + 1D - right) / 2D)), centerY = Math.Max(0D, Math.Min(1D, (top + 1D - bottom) / 2D));
                bool ellipse = path.Attribute("path") == "shape" && shape.GeometryPropertiesForExport().Child(D, "prstGeom").Attribute("prst") == "ellipse";
                if (ellipse || path.Attribute("path") == "circle" || !rasterPaths) {
                    // Circles grow from their focus to the circle through all corners, or to the edge of an ellipse.
                    fill.Radial = ellipse
                        ? new OfficeRadialGradient(centerX, centerY, 0D, centerX, centerY, Math.Max(Math.Max(centerX, 1D - centerX), Math.Max(centerY, 1D - centerY)), stops)
                        : new OfficeRadialGradient(centerX, centerY, 0D, 0.5D, 0.5D, Math.Sqrt(0.5D), stops);
                } else {
                    fill = default;
                    fill.Stops = stops;
                    fill.Painted = Place(CreateRectangularGradient(stops, left, top, right, bottom, area.Width, area.Height), area, width, height);
                    return fill;
                }

                double Share(string name) => (OfficeDrawingColorTransforms.ParsePercentage(focus.Attribute(name)) ?? 0) / 100000D;
            }

            if (rasterPaths && (area.X != 0D || area.Y != 0D || area.Width != width || area.Height != height)) {
                OfficeShape whole = OfficeShape.Rectangle(area.Width, area.Height);
                whole.StrokeWidth = 0D;
                whole.FillColor = fill.Color;
                whole.FillGradient = fill.Linear;
                whole.FillRadialGradient = fill.Radial;
                fill = default;
                fill.Stops = stops;
                fill.Painted = Place(new OfficeDrawing(area.Width, area.Height).AddShape(whole, 0D, 0D), area, width, height);
            }
            return fill;

            void ReportTurnedGradient() => AddUnsupportedShapeDiagnostic(context.Diagnostics, shape,
                "Rendered a PowerPoint gradient turned with its shape instead of keeping its own direction.", OfficeConversionLossKind.Approximation);
        }

        /// <summary>Draws a gradient that runs from an inner rectangle to the edges, which no vector gradient describes.</summary>
        private static OfficeDrawing CreateRectangularGradient(IReadOnlyList<OfficeGradientStop> stops, double left, double top, double right, double bottom, double width, double height) {
            const int size = 256;
            var image = new OfficeRasterImage(size, size);
            for (int y = 0; y < size; y++) {
                double down = Distance((y + 0.5D) / size, top, bottom);
                for (int x = 0; x < size; x++) image.SetPixel(x, y, ColorAt(Math.Max(down, Distance((x + 0.5D) / size, left, right))));
            }
            return CreateImageDrawing(image.ToBytes(OfficeImageExportFormat.Png), "image/png", width, height);

            static double Distance(double position, double before, double after) =>
                position < before ? (before - position) / before : position > 1D - after ? (position - 1D + after) / after : 0D;

            OfficeColor ColorAt(double position) {
                for (int i = 1; i < stops.Count; i++) {
                    if (position > stops[i].Offset && i < stops.Count - 1) continue;
                    double span = stops[i].Offset - stops[i - 1].Offset;
                    double share = span <= 0D ? 1D : Math.Max(0D, Math.Min(1D, (position - stops[i - 1].Offset) / span));
                    OfficeColor from = stops[i - 1].Color, to = stops[i].Color;
                    byte Mix(byte a, byte b) => (byte)Math.Round(a + (b - a) * share);
                    return OfficeColor.FromRgba(Mix(from.R, to.R), Mix(from.G, to.G), Mix(from.B, to.B), Mix(from.A, to.A));
                }
                return stops[stops.Count - 1].Color;
            }
        }

        /// <summary>Reads the stops of a gradient and adds those that show its colors change as PowerPoint does.</summary>
        internal static bool TryResolveGradientStops(OfficeXmlNode gradient,
            OfficeXmlNode colorScheme,
            OfficeXmlNode placeholderColor,
            OfficeXmlNode colorMap,
            out IReadOnlyList<OfficeGradientStop>? result) {
            result = null;
            OfficeXmlNode[] sourceStops = gradient.Child(D, "gsLst").Children(D, "gs").ToList()
                .OrderBy(stop => OfficeDrawingColorTransforms.ParsePercentage(stop.Attribute("pos")) ?? 0)
                .ToArray();
            if (sourceStops.Length < 2) return false;

            var stops = new List<OfficeGradientStop>(sourceStops.Length + 2);
            foreach (OfficeXmlNode sourceStop in sourceStops) {
                OfficeColor? color = OfficeXmlThemeColors.ResolveColor(
                    sourceStop, colorScheme, placeholderColor, colorMap);
                if (!color.HasValue) return false;
                double offset = Math.Max(0D, Math.Min(1D,
                    (OfficeDrawingColorTransforms.ParsePercentage(sourceStop.Attribute("pos")) ?? 0) / 100000D));
                stops.Add(new OfficeGradientStop(offset, color.Value));
            }

            if (stops[0].Offset > 0D) {
                stops.Insert(0, new OfficeGradientStop(0D, stops[0].Color));
            }
            if (stops[stops.Count - 1].Offset < 1D) {
                stops.Add(new OfficeGradientStop(1D, stops[stops.Count - 1].Color));
            }
            // PDF viewers take a limited number of colors, and more of them cannot be told apart.
            const int most = 1024;
            if (stops.Count > most) stops = Enumerable.Range(0, most).Select(i => stops[(int)((long)i * (stops.Count - 1) / (most - 1))]).ToList();
            result = OfficeGradientEasing.Apply(stops);
            return true;
        }
    }
}
