using OfficeIMO.Drawing;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Checks the paint retained by a PDF-backed SVG independently of its markup representation.</summary>
internal static class HtmlSvgPaintAssertions {
    internal static OfficeDrawing Read(byte[] bytes) {
        Assert.True(OfficeSvgDrawingReader.TryRead(bytes, null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        Assert.NotNull(drawing);
        return drawing;
    }

    internal static void TextPaint(OfficeDrawing drawing, byte[] bytes, string value, OfficeFontStyle? requiredStyle = null) {
        OfficeDrawingText[] text = DrawingTestTraversal.Elements(drawing).OfType<OfficeDrawingText>()
            .Where(item => item.Text == value).ToArray();
        if (text.Length > 0) {
            if (requiredStyle.HasValue) Assert.Contains(text, item => (item.Font.Style & requiredStyle.Value) == requiredStyle.Value);
            return;
        }
        // Embedded PDF faces export exact glyph contours with their accessible source text.
        // A label alone is insufficient: the same group must retain painted geometry.
        XElement group = Assert.Single(XDocument.Parse(System.Text.Encoding.UTF8.GetString(bytes)).Descendants(),
            element => element.Name.LocalName == "g" && element.Attribute("role")?.Value == "img"
                && element.Attribute("aria-label")?.Value.Trim() == value);
        Assert.Contains(group.Descendants(), element => element.Name.LocalName == "path"
            && !string.IsNullOrWhiteSpace(element.Attribute("d")?.Value));
    }

    internal static void WavyLines(OfficeDrawing drawing, OfficeColor color, int count) =>
        Assert.Equal(count, DecorationShapes(drawing, color).Count(shape => shape.PathCommands.Any(command =>
            command.Kind is OfficePathCommandKind.QuadraticBezierTo or OfficePathCommandKind.CubicBezierTo)));

    internal static void DoubleLine(OfficeDrawing drawing, OfficeColor color) =>
        Assert.Contains(DecorationShapes(drawing, color), shape => shape.PathCommands.Where(command => command.Kind == OfficePathCommandKind.MoveTo)
            .Select(command => Math.Round(command.Point.Y, 3)).Distinct().Count() == 2);

    /// <summary>Lines are filled bands, much wider than they are high.</summary>
    private static IEnumerable<OfficeShape> DecorationShapes(OfficeDrawing drawing, OfficeColor color) =>
        DrawingTestTraversal.Elements(drawing).OfType<OfficeDrawingShape>().Select(item => item.Shape)
            .Where(shape => shape.FillColor == color && shape.Width > shape.Height * 6D);
}
