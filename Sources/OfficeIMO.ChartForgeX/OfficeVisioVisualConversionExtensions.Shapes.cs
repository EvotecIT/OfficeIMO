using global::ChartForgeX.Topology;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;

namespace OfficeIMO.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static void ApplyAuthoredTopologyStyles(
        VisioPage page,
        VisualArtifactInterchangeEnvelope envelope,
        OfficeVisioVisualOptions options,
        OfficeVisioVisualConversionReport report) {
        var edges = envelope.Edges.ToDictionary(edge => edge.Id.Trim(), StringComparer.Ordinal);
        foreach (var connector in page.Connectors) {
            if (!edges.TryGetValue(connector.Id, out var edge)) continue;
            if (edge.Topology!.Opacity == 0) {
                connector.LinePattern = 0;
                connector.BeginArrow = connector.EndArrow = EndArrow.None;
                connector.Label = string.Empty;
                continue;
            }
            if (edge.Topology.StrokeWidth is double width && width > 0) {
                connector.LineWeight = width / options.PixelsPerInch;
            }
            var labelColor = edge.Topology.TextStyle?.Color?.ToHexRgba() ?? edge.LabelColor;
            if (!string.IsNullOrEmpty(connector.Label) && MapNativeColor(labelColor, "Edge", edge.Id, report) is { } color) {
                connector.TextStyle ??= new VisioTextStyle();
                connector.TextStyle.Color = color;
            }
        }

        var nativeShapes = page.Shapes.ToDictionary(shape => shape.Id, StringComparer.Ordinal);
        foreach (var node in envelope.Nodes) {
            var topology = node.Topology!;
            var contour = topology.Shape;
            bool anchor = topology.Opacity == 0 && !topology.ShowLabel && string.IsNullOrEmpty(node.Label) && string.IsNullOrEmpty(node.Subtitle);
            if (!anchor && topology.ShowLabel) ApplyCaptionAlignment(nativeShapes[node.Id.Trim()], node);
            if (!anchor && topology.SurfacePaths.Count > 0 && node.Width > 0 && node.Height > 0) {
                ApplySurface(nativeShapes[node.Id.Trim()], node, report);
                continue;
            }
            if (contour == TopologyNodeShape.TextBlock) {
                var text = nativeShapes[node.Id.Trim()];
                text.LinePattern = text.FillPattern = 0;
                continue;
            }
            if (!anchor && contour == null && topology.CornerRadius.GetValueOrDefault() <= 0D) continue;
            var shape = nativeShapes[node.Id.Trim()];
            // Free connector tips can be glued to transparent topology nodes.
            // Keep the connection point without drawing a box or a generated ID.
            if (anchor) {
                shape.Text = string.Empty;
                shape.FillPattern = 0;
                shape.LinePattern = 0;
            }
            if (contour == null && topology.CornerRadius.GetValueOrDefault() <= 0D) continue;

            // Only replace the native contour, retaining the graph kind's styling, text and connection points.
            string? name = contour switch {
                TopologyNodeShape.Rectangle or TopologyNodeShape.Rounded => "Rectangle",
                TopologyNodeShape.Circle => "Circle",
                TopologyNodeShape.Ellipse => "Ellipse",
                TopologyNodeShape.Diamond => "Diamond",
                _ => null
            };
            if (name != null) shape.NameU = name;

            string? source = contour switch {
                TopologyNodeShape.Rounded when topology.CornerRadius.GetValueOrDefault(1D) > 0D => "rounded corners",
                null or TopologyNodeShape.Rectangle when topology.CornerRadius.GetValueOrDefault() > 0D => "rounded corners",
                TopologyNodeShape.Circle when Math.Abs(shape.Width.ToInches() - shape.Height.ToInches()) > 0.000001D => "circular contour in non-square bounds",
                _ when name == null => $"'{contour}' contour",
                _ => null
            };
            if (source == null) continue;
            report.Warn(OfficeVisioVisualDiagnosticCode.NodeShapeNormalized, OfficeVisioVisualEntityKind.Node, node.Id, "nodeShape",
                $"Node '{node.Id}' {source} could not be reproduced by the native '{shape.MasterNameU}' shape. The authored contour remains in the CFX envelope.");
        }
    }

    private static void ApplyCaptionAlignment(VisioShape shape, VisualArtifactInterchangeNode node) {
        // Source extensions are also readable with the published ChartForgeX 5.0.0 model.
        node.Extensions.TryGetValue("drawio.align", out var align);
        node.Extensions.TryGetValue("drawio.verticalAlign", out var vertical);
        OfficeAlignment? horizontal = align switch {
            "left" => OfficeAlignment.Left,
            "center" => OfficeAlignment.Center,
            "right" => OfficeAlignment.Right,
            _ => null
        };
        VisioTextVerticalAlignment? position = vertical switch {
            "top" => VisioTextVerticalAlignment.Top,
            "middle" => VisioTextVerticalAlignment.Middle,
            "bottom" => VisioTextVerticalAlignment.Bottom,
            _ => null
        };
        if (horizontal == null && position == null) return;
        shape.TextStyle ??= new VisioTextStyle();
        if (horizontal.HasValue) shape.TextStyle.HorizontalAlignment = horizontal;
        if (position.HasValue) shape.TextStyle.VerticalAlignment = position;
    }
}
