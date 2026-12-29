using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt.Model {
    /// <summary>The drawn paths of a binary shape that has no preset type, in points from the corner of its frame.</summary>
    internal sealed class LegacyPptFreeform {
        private const double PointsPerMasterUnit = 72D / 576D;
        private const ushort TextRectanglesPropertyId = 0x0157;

        private LegacyPptFreeform(double width, double height, IReadOnlyList<OfficeArtCustomPathGroup> paths,
            (double Left, double Top, double Right, double Bottom)? textArea) {
            Width = width;
            Height = height;
            Paths = paths;
            TextArea = textArea;
        }

        internal double Width { get; }
        internal double Height { get; }
        internal IReadOnlyList<OfficeArtCustomPathGroup> Paths { get; }

        /// <summary>Where the text goes, as shares of the frame, or null for the whole frame.</summary>
        internal (double Left, double Top, double Right, double Bottom)? TextArea { get; }

        /// <summary>Reads the paths, or returns null when the shape has none that can be drawn.</summary>
        internal static LegacyPptFreeform? TryRead(IReadOnlyList<OfficeArtProperty> properties, LegacyPptBounds bounds) {
            if (!OfficeArtCustomPathProjector.HasPath(properties)) return null;
            // A straight horizontal or vertical path has no extent on one axis.
            double width = Math.Max(1, bounds.Width) * PointsPerMasterUnit, height = Math.Max(1, bounds.Height) * PointsPerMasterUnit;
            return OfficeArtCustomPathProjector.TryProject(properties, width, height, static _ => { }, CancellationToken.None, allowPaintGroups: true,
                    out OfficeArtCustomPathProjection? projection, out _) && projection!.Groups.Count > 0
                    && projection.Groups.All(group => group.Commands.All(command => Fits(command.Point) && Fits(command.ControlPoint1) && Fits(command.ControlPoint2)))
                ? new LegacyPptFreeform(width, height, projection.Groups, ReadTextArea(properties))
                : null;

            // No drawn shape reaches a million times its size, which DrawingML could not hold.
            bool Fits(OfficePoint point) => Math.Abs(point.X) <= width * 1E6D && Math.Abs(point.Y) <= height * 1E6D;
        }

        /// <summary>Gives shape properties the paths as their geometry.</summary>
        internal void ApplyTo(OfficeXmlNode shapeProperties) =>
            PowerPointSlide.SetCustomGeometry(shapeProperties, Width, Height,
                Paths.Select(path => (path.Commands, !path.NoFill, !path.NoLine)).ToArray(), TextArea);

        private static (double Left, double Top, double Right, double Bottom)? ReadTextArea(IReadOnlyList<OfficeArtProperty> properties) {
            OfficeArtProperty? property = properties.LastOrDefault(item => item.PropertyId == TextRectanglesPropertyId);
            if (property?.IsComplex != true || property.ComplexData.Length < 22) return null;
            OfficeArtComplexData data = property.ComplexData;
            if ((data[0] | data[1] << 8) == 0 || (data[4] | data[5] << 8) != 16) return null;
            double left = Scalar(0x0140, 0), top = Scalar(0x0141, 0), right = Scalar(0x0142, 21600), bottom = Scalar(0x0143, 21600);
            if (right <= left || bottom <= top) return null;
            int[] sides = Enumerable.Range(0, 4).Select(index => Int32(6 + index * 4)).ToArray();
            // Values from 0x80000000 on refer to formulas.
            if (sides.Any(side => unchecked((uint)side) is >= 0x80000000U and <= 0x8000007FU)) return null;
            var area = (Left: (sides[0] - left) / (right - left), Top: (sides[1] - top) / (bottom - top),
                Right: (sides[2] - left) / (right - left), Bottom: (sides[3] - top) / (bottom - top));
            return area.Right > area.Left && area.Bottom > area.Top
                && Math.Max(Math.Max(Math.Abs(area.Left), Math.Abs(area.Right)), Math.Max(Math.Abs(area.Top), Math.Abs(area.Bottom))) < 1000D ? area : null;

            int Int32(int offset) => data[offset] | data[offset + 1] << 8 | data[offset + 2] << 16 | data[offset + 3] << 24;
            double Scalar(ushort id, int fallback) =>
                OfficeArtProperty.GetScalarProperty(properties, id) is { } value ? unchecked((int)value.Value) : fallback;
        }
    }
}
