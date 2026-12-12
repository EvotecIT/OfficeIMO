using global::ChartForgeX.Topology;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;

namespace OfficeIMO.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static void ApplyAuthoredNodeShapes(
        VisioPage page,
        VisualArtifactInterchangeEnvelope envelope,
        OfficeVisioVisualConversionReport report) {
        var hiddenEdges = new HashSet<string>(envelope.Edges.Where(edge => edge.Topology?.Opacity == 0)
            .Select(edge => edge.Id.Trim()), StringComparer.Ordinal);
        foreach (var connector in page.Connectors) {
            if (!hiddenEdges.Contains(connector.Id)) continue;
            connector.LinePattern = 0;
            connector.BeginArrow = connector.EndArrow = EndArrow.None;
            connector.Label = string.Empty;
        }

        var nativeShapes = page.Shapes.ToDictionary(shape => shape.Id, StringComparer.Ordinal);
        foreach (var node in envelope.Nodes) {
            var topology = node.Topology!;
            var contour = topology.Shape;
            bool anchor = topology.Opacity == 0 && !topology.ShowLabel && string.IsNullOrEmpty(node.Label) && string.IsNullOrEmpty(node.Subtitle);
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
}
