using System.Xml.Linq;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingOvalLineMarkerTests {
    [Fact]
    public void OvalMarkerIsAnEllipseOfCubicCurvesAlignedWithTheLine() {
        var marker = new OfficeLineMarker(OfficeLineMarkerKind.Oval, 10, 20);
        IReadOnlyList<OfficePathCommand> commands = OfficeLineMarkerGeometry.CreateContourCommands(marker,
            new OfficePoint(100, 50), new OfficePoint(0, 1));

        Assert.Equal(4, commands.Count(command => command.Kind == OfficePathCommandKind.CubicBezierTo));
        Assert.DoesNotContain(commands, command => command.Kind == OfficePathCommandKind.LineTo);
        Assert.Equal(OfficePathCommandKind.Close, commands[commands.Count - 1].Kind);
        // The oval runs back from the tip along the line: its far end is the tip, its width is across the line.
        OfficePoint[] ends = commands.Where(command => command.Kind != OfficePathCommandKind.Close).Select(command => command.Point).ToArray();
        Assert.Contains(ends, point => Near(point, 100, 50));
        Assert.Contains(ends, point => Near(point, 100, 30));
        Assert.Contains(ends, point => Near(point, 95, 40));
        Assert.Contains(ends, point => Near(point, 105, 40));
    }

    [Fact]
    public void SvgOvalMarkerIsWrittenAsACurvedPath() {
        OfficeShape line = OfficeShape.Line(0, 0, 80, 0);
        line.StrokeColor = OfficeColor.Black; line.StrokeWidth = 2;
        line.StrokeEndMarker = new OfficeLineMarker(OfficeLineMarkerKind.Oval, 12, 12);
        XElement svg = XElement.Parse(OfficeDrawingSvgExporter.ToSvg(new OfficeDrawing(100, 40).AddShape(line, 10, 20)));
        XNamespace ns = "http://www.w3.org/2000/svg";

        Assert.Empty(svg.Descendants(ns + "polygon"));
        Assert.Contains(svg.Descendants(ns + "path"), path => ((string?)path.Attribute("d"))?.Contains('C') == true);
    }

    private static bool Near(OfficePoint point, double x, double y) => Math.Abs(point.X - x) < 1E-9 && Math.Abs(point.Y - y) < 1E-9;
}
