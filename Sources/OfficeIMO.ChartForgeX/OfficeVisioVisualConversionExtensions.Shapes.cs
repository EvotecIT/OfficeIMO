using global::ChartForgeX.Topology;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;

namespace OfficeIMO.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static void ApplyAuthoredNodeShapes(
        VisioPage page,
        VisualArtifactInterchangeEnvelope envelope,
        OfficeVisioVisualConversionReport report) {
        var nativeShapes = page.Shapes.ToDictionary(shape => shape.Id, StringComparer.Ordinal);
        foreach (var node in envelope.Nodes) {
            var topology = node.Topology!;
            var contour = topology.Shape;
            var shape = nativeShapes[node.Id];
            // Free connector tips can be glued to transparent topology nodes.
            // Keep the connection point without drawing a box or a generated ID.
            if (topology.Opacity == 0 && !topology.ShowLabel && string.IsNullOrEmpty(node.Label) && string.IsNullOrEmpty(node.Subtitle)) {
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
}
