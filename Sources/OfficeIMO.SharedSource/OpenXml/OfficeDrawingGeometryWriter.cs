using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.OpenXml.Internal {
    /// <summary>Writes the freeform outline of a DrawingML shape.</summary>
    internal static class OfficeDrawingGeometryWriter {
        private const int D = OfficeXmlNamespaces.DrawingML;
        private const long CoordinateSize = 100000L;
        private const long MinimumDrawingCoordinate = -27273042329600L, MaximumDrawingCoordinate = 27273042316900L;

        /// <summary>
        /// Replaces the outline in shape properties with paths in points from the corner of the frame. <paramref name="textArea"/> is
        /// where the text goes, as shares of the frame, or null for the whole frame.
        /// </summary>
        internal static void SetCustomGeometry(OfficeXmlNode properties, double width, double height,
            IReadOnlyList<(IReadOnlyList<OfficePathCommand> Commands, bool Filled, bool Stroked)> paths,
            (double Left, double Top, double Right, double Bottom)? textArea = null) {
            var frame = OfficeShape.Rectangle(width, height);
            OfficeXmlNode custom = properties.CreateElement(D, "custGeom");
            AppendChild(custom, "avLst");
            if (textArea is { } area) {
                // Guides keep the area in proportion when the shape is resized.
                OfficeXmlNode guides = AppendChild(custom, "gdLst");
                AddShare("textLeft", "w", area.Left);
                AddShare("textTop", "h", area.Top);
                AddShare("textRight", "w", area.Right);
                AddShare("textBottom", "h", area.Bottom);
                AppendTextRectangle(custom, "textLeft", "textTop", "textRight", "textBottom");

                void AddShare(string name, string size, double share) {
                    OfficeXmlNode guide = AppendChild(guides, "gd");
                    guide.SetAttribute("name", name);
                    guide.SetAttribute("fmla", "*/ " + size + " " + ((long)Math.Round(share * 1000000D)).ToString(CultureInfo.InvariantCulture) + " 1000000");
                }
            } else {
                AppendTextRectangle(custom);
            }
            OfficeXmlNode list = AppendChild(custom, "pathLst");
            foreach ((IReadOnlyList<OfficePathCommand> commands, bool filled, bool stroked) in paths) {
                OfficeXmlNode path = AppendPath(list, frame, commands);
                if (!filled) path.SetAttribute("fill", "none");
                if (!stroked) path.SetBooleanAttribute("stroke", false);
            }
            OfficeXmlNode transform = properties.Child(D, "xfrm");
            properties.RemoveChildren(D, "prstGeom");
            properties.InsertBefore(custom, transform.NextSibling);
        }

        /// <summary>
        /// States where the text of a freeform goes, the whole frame by default. PowerPoint takes a missing rectangle as empty and
        /// moves the text to the corner.
        /// </summary>
        internal static void AppendTextRectangle(OfficeXmlNode custom, string left = "0", string top = "0", string right = "r", string bottom = "b") {
            OfficeXmlNode rectangle = AppendChild(custom, "rect");
            rectangle.SetAttribute("l", left);
            rectangle.SetAttribute("t", top);
            rectangle.SetAttribute("r", right);
            rectangle.SetAttribute("b", bottom);
        }

        internal static OfficeXmlNode AppendPath(OfficeXmlNode list, OfficeShape geometry, IReadOnlyList<OfficePathCommand> commands) {
            OfficeXmlNode path = AppendChild(list, "path");
            path.SetInt64Attribute("w", CoordinateSize);
            path.SetInt64Attribute("h", CoordinateSize);
            foreach (OfficePathCommand command in commands) {
                switch (command.Kind) {
                    case OfficePathCommandKind.MoveTo:
                        AppendPoint(AppendChild(path, "moveTo"), command.Point, geometry);
                        break;
                    case OfficePathCommandKind.LineTo:
                        AppendPoint(AppendChild(path, "lnTo"), command.Point, geometry);
                        break;
                    case OfficePathCommandKind.QuadraticBezierTo:
                        OfficeXmlNode quadratic = AppendChild(path, "quadBezTo");
                        AppendPoint(quadratic, command.ControlPoint1, geometry);
                        AppendPoint(quadratic, command.Point, geometry);
                        break;
                    case OfficePathCommandKind.CubicBezierTo:
                        OfficeXmlNode cubic = AppendChild(path, "cubicBezTo");
                        AppendPoint(cubic, command.ControlPoint1, geometry);
                        AppendPoint(cubic, command.ControlPoint2, geometry);
                        AppendPoint(cubic, command.Point, geometry);
                        break;
                    case OfficePathCommandKind.Close:
                        AppendChild(path, "close");
                        break;
                    default:
                        throw new ArgumentException(
                            "The shared path contains an unsupported command.", nameof(geometry));
                }
            }

            return path;
        }

        internal static OfficeXmlNode AppendChild(OfficeXmlNode parent, string localName) =>
            parent.Append(parent.CreateElement(D, localName));

        private static void AppendPoint(OfficeXmlNode command, OfficePoint point, OfficeShape geometry) {
            OfficeXmlNode element = AppendChild(command, "pt");
            element.SetAttribute("x", ScaleCoordinate(point.X, geometry.Width));
            element.SetAttribute("y", ScaleCoordinate(point.Y, geometry.Height));
        }

        private static string ScaleCoordinate(double value, double sourceSize) {
            double normalized = value / sourceSize
                * CoordinateSize;
            double rounded = Math.Round(normalized,
                MidpointRounding.AwayFromZero);
            if (double.IsNaN(rounded) || double.IsInfinity(rounded)
                || rounded < MinimumDrawingCoordinate
                || rounded > MaximumDrawingCoordinate) {
                throw new ArgumentException(
                    "The shared path contains a coordinate that cannot be represented by DrawingML.");
            }
            long scaled = checked((long)rounded);
            return scaled.ToString(CultureInfo.InvariantCulture);
        }
    }
}
