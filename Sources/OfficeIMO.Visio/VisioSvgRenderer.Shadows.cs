using System.Globalization;
using System.Xml;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    internal static partial class VisioSvgRenderer {
        /// <summary>Writes the shadow behind the shape or connector that casts it.</summary>
        private static void WriteShadow(XmlWriter writer, VisioPage page, string id, VisioShadowOutlines? outlines,
            Func<(double X, double Y), OfficePoint> map, OfficePoint pin, VisioRenderProjection projection) {
            if (outlines == null) return;
            Func<(double X, double Y), OfficePoint> place = outlines.Shadow.Place(map, pin, projection.PhysicalDensity);
            Color color = outlines.Shadow.Color;
            writer.WriteStartElement("g", SvgNamespace);
            writer.WriteAttributeString("data-officeimo-shadow", "true");
            if (outlines.Blur(place, projection.PhysicalDensity) is { } blurred) {
                string filter = "visio-shadow-" + page.Id.ToString(CultureInfo.InvariantCulture) + "-" + SvgId(id);
                writer.WriteAttributeString("filter", "url(#" + filter + ")");
                if (blurred.Opacity < 1D) writer.WriteNumberAttribute("opacity", blurred.Opacity);
                color = blurred.Color;
                writer.WriteStartElement("filter", SvgNamespace);
                writer.WriteAttributeString("id", filter);
                writer.WriteAttributeString("filterUnits", "userSpaceOnUse");
                writer.WriteAttributeString("color-interpolation-filters", "sRGB");
                writer.WriteNumberAttribute("x", blurred.LocalLeft + blurred.OffsetX);
                writer.WriteNumberAttribute("y", blurred.LocalTop + blurred.OffsetY);
                writer.WriteNumberAttribute("width", blurred.LocalWidth);
                writer.WriteNumberAttribute("height", blurred.LocalHeight);
                writer.WriteStartElement("feGaussianBlur", SvgNamespace);
                writer.WriteNumberAttribute("stdDeviation", blurred.Sigma);
                writer.WriteEndElement();
                writer.WriteEndElement();
            }
            if (outlines.Filled.Count > 0) {
                writer.WriteStartElement("path", SvgNamespace);
                writer.WriteAttributeString("d", string.Join(" ", outlines.Filled.Select(path => FormatPath(path, place))));
                OfficeSvgFormatting.WriteColorAttribute(writer, "fill", color);
                writer.WriteAttributeString("fill-rule", "evenodd");
                writer.WriteEndElement();
            }
            double weight = Math.Max(outlines.Weight * projection.PhysicalDensity, VisioLineRendering.HairlineWidth);
            foreach (VisioShapeGeometryPath path in outlines.Stroked) {
                writer.WriteStartElement("path", SvgNamespace);
                writer.WriteAttributeString("d", FormatPath(path, place));
                writer.WriteAttributeString("fill", "none");
                OfficeSvgFormatting.WriteColorAttribute(writer, "stroke", color);
                writer.WriteNumberAttribute("stroke-width", weight);
                writer.WriteStrokeLineCapAttribute(OfficeStrokeLineCap.Round);
                writer.WriteStrokeLineJoinAttribute(OfficeStrokeLineJoin.Round);
                WriteDashes(writer, outlines.LinePattern, weight, roundCaps: true);
                writer.WriteEndElement();
            }
            foreach (VisioArrowOutline arrow in outlines.Arrows) WriteArrow(writer, arrow, color, projection, place);
            writer.WriteEndElement();
        }
    }
}
