using System.Globalization;
using System.Xml.Linq;
using global::ChartForgeX.Topology;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static bool HasFill(TopologyPathDecoration part) => part.Fill is { A: > 0 };
    private static bool HasStroke(TopologyPathDecoration part) => part.Stroke is { A: > 0 } && part.StrokeWidth > 0;

    private static void ApplySurface(VisioShape shape, VisualArtifactInterchangeNode node, OfficeVisioVisualConversionReport report) {
        var parts = node.Topology!.SurfacePaths;
        var width = node.Width!.Value;
        var height = node.Height!.Value;
        shape.PreservedGeometrySections.Clear();
        foreach (var part in parts)
            shape.PreservedGeometrySections.Add(SurfaceSection(part, shape.PreservedGeometrySections.Count, width, height));
        if (node.Topology.Opacity == 0 || node.Topology.SurfaceOpacity == 0) {
            shape.FillPattern = shape.LinePattern = 0;
            if (node.Topology.Opacity == 0) shape.Text = string.Empty;
            return;
        }
        var fill = parts.FirstOrDefault(HasFill)?.Fill;
        var pen = parts.FirstOrDefault(HasStroke);
        shape.FillPattern = fill.HasValue ? 1 : 0;
        shape.LinePattern = pen == null ? 0 : 1;
        if (fill is { } f) shape.FillColor = OfficeColor.FromRgb(f.R, f.G, f.B);
        if (pen?.Stroke is { } stroke) {
            shape.LineColor = OfficeColor.FromRgb(stroke.R, stroke.G, stroke.B);
            shape.LineWeight = pen.StrokeWidth * shape.Width.ToInches() / width;
        }
        if (node.Topology.Opacity < 1 || node.Topology.SurfaceOpacity < 1 ||
            parts.Any(p => HasFill(p) && (!p.Fill.Equals(fill) || p.Fill?.A != 255) ||
            HasStroke(p) && (!p.Stroke.Equals(pen?.Stroke) || p.Stroke?.A != 255 ||
            p.StrokeWidth != pen?.StrokeWidth || p.DashPattern?.Count > 0))) {
            report.Warn(OfficeVisioVisualDiagnosticCode.NodeShapeNormalized, OfficeVisioVisualEntityKind.Node, node.Id,
                "nodeSurfacePaint", $"Node '{node.Id}' keeps editable contours with one solid fill and line style shared by its geometry sections.");
        }
    }

    // TopologyPathDecoration exports normalized absolute M/L/C commands in node-local units.
    private static XElement SurfaceSection(TopologyPathDecoration part, int index, double width, double height) {
        XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
        XElement Cell(string name, double value) => new(ns + "Cell", new XAttribute("N", name), new XAttribute("V", value));
        var section = new XElement(ns + "Section", new XAttribute("N", "Geometry"), new XAttribute("IX", index),
            Cell("NoFill", HasFill(part) ? 0 : 1), Cell("NoLine", HasStroke(part) ? 0 : 1));
        var tokens = part.PathData.Split(' ');
        int i = 0, row = 0;
        double Read() => double.Parse(tokens[i++], CultureInfo.InvariantCulture);
        double startX = 0, startY = 0, x = 0, y = 0;
        XElement Row(string type, double u, double v) => new(ns + "Row", new XAttribute("T", type),
            new XAttribute("IX", ++row), Cell("X", u), Cell("Y", v));
        void Close() {
            if (part.Close && row > 0 && (x != startX || y != startY))
                section.Add(Row("RelLineTo", startX, startY));
        }
        while (i < tokens.Length) {
            var command = tokens[i++];
            if (command == "M") Close();
            if (command == "C") {
                var a = Read() / width;
                var b = 1 - Read() / height;
                var c = Read() / width;
                var d = 1 - Read() / height;
                var curve = Row("RelCubBezTo", x = Read() / width, y = 1 - Read() / height);
                curve.Add(Cell("A", a), Cell("B", b), Cell("C", c), Cell("D", d));
                section.Add(curve);
            } else {
                x = Read() / width;
                y = 1 - Read() / height;
                if (command == "M") { startX = x; startY = y; }
                section.Add(Row(command == "M" ? "RelMoveTo" : "RelLineTo", x, y));
            }
        }
        Close();
        return section;
    }
}
