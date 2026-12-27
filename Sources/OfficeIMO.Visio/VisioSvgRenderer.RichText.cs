using System.Xml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal static partial class VisioSvgRenderer {
    private static void WriteRichText(XmlWriter writer, VisioRichTextProjection projection,
        double x, double y, VisioTextStyle? style, double rotationRadians, double width, double height,
        bool connectorLabel, bool labelAdjusted, CancellationToken cancellationToken) {
        OfficeTextMeasurer measurer = OfficeTextMeasurer.Create(new OfficeFontInfo("Arial", 10D));
        double pivotY = y;
        OfficeRichTextBlockLayout layout = VisioRichTextLayout.Create(projection, style, width, ref y, ref height,
            (text, size, family, fontStyle) => MeasureSvgTextWidth(measurer, text, size, family ?? "Arial", fontStyle),
            cancellationToken);
        writer.WriteStartElement("g", SvgNamespace);
        writer.WriteAttributeString("data-officeimo-rich-text", "true");
        ConfigureSvgTextAttributes(writer, style, labelAdjusted);
        if (ResolveTextBackground(style) is OfficeColor background && background.A > 0) {
            OfficeTextBlockBackgroundBounds bounds = VisioRichTextLayout.Background(layout, projection, style,
                x, y, width, height, 3D, 2D);
            writer.WriteStartElement("rect", SvgNamespace);
            writer.WriteAttributeString("x", OfficeSvgFormatting.FormatNumber(bounds.Left));
            writer.WriteAttributeString("y", OfficeSvgFormatting.FormatNumber(bounds.Top));
            writer.WriteAttributeString("width", OfficeSvgFormatting.FormatNumber(bounds.Width));
            writer.WriteAttributeString("height", OfficeSvgFormatting.FormatNumber(bounds.Height));
            OfficeSvgFormatting.WriteColorAttribute(writer, "fill", background);
            if (Math.Abs(rotationRadians) > 0.000001D)
                writer.WriteAttributeString("transform", FormatTextRotation(rotationRadians, x, pivotY));
            ConfigureTextBackgroundAttributes(writer, connectorLabel, labelAdjusted);
            writer.WriteEndElement();
        }
        var markup = new StringBuilder();
        markup.AppendSvgRichTextBlock(layout, x - width / 2D, y - height / 2D, width, height,
            projection.RenderAlignment, VisioDrawingTextAlignment.ToOfficeTextVerticalAlignment(style?.VerticalAlignment),
            RadiansToDegrees(-rotationRadians), x, pivotY, centerLineInLineHeight: false);
        writer.WriteRaw(markup.ToString());
        writer.WriteEndElement();
    }
}
