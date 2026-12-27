using System.Text;
using System.Xml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    internal static partial class VisioSvgRenderer {
        /// <summary>Writes the shape's cached FillGradient as a user-space SVG gradient and returns its paint reference.</summary>
        private static string? WriteFillGradient(XmlWriter writer, VisioPage page, VisioShape shape, VisioRenderProjection projection,
            List<VisioShapeGeometryPath> outlines) {
            if (shape.FillPattern == 0 || shape.FillColor.A == 0 ||
                !VisioFillGradient.TryResolve(shape, out VisioFillGradient? gradient, out _)) return null;
            VisioNativeShapeTransform transform = VisioNativeShapeTransform.Create(shape);
            OfficePoint Map(double x, double y) {
                OfficePoint point = transform.PagePoint(x, y);
                (double sx, double sy) = ToSvg(page, point.X, point.Y, projection);
                return new OfficePoint(sx, sy);
            }
            if (!gradient!.TryPlace(shape, Map, out OfficePoint start, out OfficePoint end, out OfficeTransform frame)) return null;
            string id = "visio-fill-" + page.Id.ToString(System.Globalization.CultureInfo.InvariantCulture) + "-" + SvgId(shape.Id);
            writer.WriteStartElement("defs", SvgNamespace);
            if (gradient.IsLinear) {
                WriteLinearGradient(writer, id, start, end, gradient.Stops);
            } else if (gradient.IsRectangular) {
                WriteRectangularGradient(writer, id, gradient.Sides(frame, outlines.Where(path => path.CanFill)
                    .SelectMany(path => VisioDrawingProjection.CommandPoints(VisioDrawingProjection.CreateCommands(path, Map, close: true)))));
            } else {
                writer.WriteStartElement("radialGradient", SvgNamespace);
                writer.WriteAttributeString("id", id);
                writer.WriteAttributeString("gradientUnits", "userSpaceOnUse");
                writer.WriteAttributeString("cx", "0.5");
                writer.WriteAttributeString("cy", "0.5");
                writer.WriteAttributeString("r", "0.5");
                writer.WriteAttributeString("gradientTransform", "matrix(" + Format(frame.M11) + " " + Format(frame.M12) + " " +
                    Format(frame.M21) + " " + Format(frame.M22) + " " + Format(frame.OffsetX) + " " + Format(frame.OffsetY) + ")");
                WriteGradientStops(writer, gradient.Stops);
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
            return "url(#" + id + ")";
        }

        private static void WriteLinearGradient(XmlWriter writer, string id, OfficePoint start, OfficePoint end, IReadOnlyList<OfficeGradientStop> stops) {
            writer.WriteStartElement("linearGradient", SvgNamespace);
            writer.WriteAttributeString("id", id);
            writer.WriteAttributeString("gradientUnits", "userSpaceOnUse");
            writer.WriteNumberAttribute("x1", start.X);
            writer.WriteNumberAttribute("y1", start.Y);
            writer.WriteNumberAttribute("x2", end.X);
            writer.WriteNumberAttribute("y2", end.Y);
            WriteGradientStops(writer, stops);
            writer.WriteEndElement();
        }

        // SVG has no rectangular gradient: a pattern as large as the gradient holds two linear ones that meet on its diagonals.
        private static void WriteRectangularGradient(XmlWriter writer, string id, IReadOnlyList<VisioFillGradient.RectangularSide> sides) {
            OfficePoint[] points = sides.SelectMany(side => side.Regions).SelectMany(region => region).ToArray();
            double left = points.Min(point => point.X), top = points.Min(point => point.Y);
            for (int index = 0; index < sides.Count; index++) WriteLinearGradient(writer, id + "-" + Format(index), sides[index].Start, sides[index].End, sides[index].Stops);
            writer.WriteStartElement("pattern", SvgNamespace);
            writer.WriteAttributeString("id", id);
            writer.WriteAttributeString("patternUnits", "userSpaceOnUse");
            writer.WriteNumberAttribute("x", left);
            writer.WriteNumberAttribute("y", top);
            writer.WriteNumberAttribute("width", points.Max(point => point.X) - left);
            writer.WriteNumberAttribute("height", points.Max(point => point.Y) - top);
            for (int index = 0; index < sides.Count; index++) {
                writer.WriteStartElement("path", SvgNamespace);
                writer.WriteAttributeString("d", string.Join(" ", sides[index].Regions.Select(region =>
                    "M " + string.Join(" L ", region.Select(point => Format(point.X) + " " + Format(point.Y))) + " Z")));
                writer.WriteAttributeString("fill", "url(#" + id + "-" + Format(index) + ")");
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
        }

        private static void WriteGradientStops(XmlWriter writer, IReadOnlyList<OfficeGradientStop> stops) {
            foreach (OfficeGradientStop stop in stops) {
                writer.WriteStartElement("stop", SvgNamespace);
                writer.WriteNumberAttribute("offset", stop.Offset);
                writer.WriteAttributeString("stop-color", OfficeSvgFormatting.ToCssColor(OfficeColor.FromRgb(stop.Color.R, stop.Color.G, stop.Color.B)));
                if (stop.Color.A < 255) writer.WriteNumberAttribute("stop-opacity", stop.Color.A / 255D);
                writer.WriteEndElement();
            }
        }

        /// <summary>The identity of a shape or connector as part of an SVG id. Different identities stay different.</summary>
        private static string SvgId(string value) {
            var builder = new StringBuilder(value.Length);
            foreach (char character in value) {
                if (char.IsLetterOrDigit(character)) builder.Append(character);
                else builder.Append('_').Append(((int)character).ToString("x4", System.Globalization.CultureInfo.InvariantCulture));
            }
            return builder.ToString();
        }
    }
}
