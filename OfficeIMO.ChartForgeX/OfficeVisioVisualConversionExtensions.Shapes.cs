using global::ChartForgeX.Topology;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;

namespace OfficeIMO.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static void ApplyAuthoredNodeShapes(
        VisioPage page,
        VisualArtifactInterchangeEnvelope envelope,
        OfficeVisioVisualConversionReport report) {
        if (!envelope.Nodes.Any(node => node.Topology!.Shape.HasValue || node.Topology!.CornerRadius.GetValueOrDefault() > 0D)) return;

        var nativeShapes = page.Shapes.ToDictionary(shape => shape.Id, StringComparer.Ordinal);
        foreach (var node in envelope.Nodes) {
            var topology = node.Topology!;
            var contour = topology.Shape;
            if (contour == null && topology.CornerRadius.GetValueOrDefault() <= 0D) continue;
            var shape = nativeShapes[node.Id];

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
