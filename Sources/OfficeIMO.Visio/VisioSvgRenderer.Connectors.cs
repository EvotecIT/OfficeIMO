using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    internal static partial class VisioSvgRenderer {
        private static void WriteConnector(XmlWriter writer, VisioPage page, VisioConnector connector, VisioSvgRenderSettings options, VisioRenderProjection projection, VisioRenderLabelLayout? labelLayout, VisioNativeTextStyleResolver textStyles) {
            List<(double X, double Y)> points = GetConnectorPoints(connector);
            writer.WriteStartElement("g", SvgNamespace);
            writer.WriteAttributeString("data-visio-connector-id", connector.Id);

            OfficePoint Map((double X, double Y) point) {
                (double mappedX, double mappedY) = ToSvg(page, point.X, point.Y, projection);
                return new OfficePoint(mappedX, mappedY);
            }
            bool visibleLine = VisioConnectorGeometry.HasVisibleLine(connector);
            double strokeWidth = Math.Max(connector.LineWeight * projection.PhysicalDensity, VisioLineRendering.HairlineWidth);
            List<VisioShapeGeometryPath> outlines = VisioLineRendering.GetOutlines(connector, projection.DrawingToPhysical, options.InheritedGeometry, out List<VisioArrowOutline> arrows, out _);
            if (VisioShadowOutlines.Create(connector, outlines, arrows) is { } shadow)
                WriteShadow(writer, page, connector.Id, shadow, Map, VisioLineRendering.Center(outlines) is { } center ? Map(center) : default, projection);
            List<VisioShapeGeometryPath> filled = VisioConnectorGeometry.GetFilledOutlines(connector, outlines);
            if (filled.Count > 0) {
                writer.WriteStartElement("path", SvgNamespace);
                writer.WriteAttributeString("d", string.Join(" ", filled.Select(path => FormatPath(path, Map))));
                OfficeSvgFormatting.WriteColorAttribute(writer, "fill", connector.LoadedFillColor);
                writer.WriteAttributeString("fill-rule", "evenodd");
                writer.WriteAttributeString("stroke", "none");
                writer.WriteEndElement();
            }
            foreach (VisioShapeGeometryPath path in outlines) {
                // Hidden outlines beside the route are of no use to a reader of the SVG.
                if (path.NoLine && outlines.Count > 1) continue;
                writer.WriteStartElement("path", SvgNamespace);
                writer.WriteAttributeString("d", FormatPath(path, Map));
                writer.WriteAttributeString("fill", "none");
                if (!visibleLine || path.NoLine) {
                    writer.WriteAttributeString("stroke", "none");
                } else {
                    OfficeSvgFormatting.WriteColorAttribute(writer, "stroke", connector.LineColor);
                    writer.WriteNumberAttribute("stroke-width", strokeWidth);
                    writer.WriteStrokeLineCapAttribute(OfficeStrokeLineCap.Round);
                    writer.WriteStrokeLineJoinAttribute(OfficeStrokeLineJoin.Round);
                    WriteDashes(writer, connector.LinePattern, strokeWidth, roundCaps: true);
                }
                writer.WriteEndElement();
            }
            if (visibleLine) foreach (VisioArrowOutline arrow in arrows) WriteArrow(writer, arrow, connector.LineColor, projection, Map);

            if (options.RenderConnectorLabels && !string.IsNullOrEmpty(connector.Label)) {
                VisioRenderConnectorLabelPlacement label = labelLayout?.Resolve(connector, points) ?? VisioRenderLabelLayout.ResolveUnadjusted(connector, points, projection);
                (double labelCenterX, double labelCenterY) = VisioConnectorGeometry.GetLabelCenter(connector, label.X, label.Y, label.Width, label.Height, projection.DrawingToPhysical);
                (double x, double y) = ToSvg(page, labelCenterX, labelCenterY, projection);
                double maxWidth = label.Width * projection.GeometryDensity;
                double maxHeight = label.Height * projection.GeometryDensity;
                WriteText(
                    writer,
                    connector.Label!,
                    x,
                    y,
                    VisioTextBackground.Effective(connector),
                    defaultSize: 9D,
                    projection.PhysicalDensity,
                    rotateRadians: VisioConnectorLabelFrame.ResolveAngle(connector),
                    maxWidth,
                    maxHeight,
                    connectorLabel: true,
                    labelAdjusted: label.Adjusted,
                    richText: VisioRichTextProjection.Create(page, connector, projection.PhysicalDensity, options.CancellationToken, textStyles),
                    cancellationToken: options.CancellationToken);
            }

            writer.WriteEndElement();
        }

        private static List<(double X, double Y)> GetConnectorPoints(VisioConnector connector) {
            return VisioConnectorGeometry.GetPoints(connector);
        }



    }
}
