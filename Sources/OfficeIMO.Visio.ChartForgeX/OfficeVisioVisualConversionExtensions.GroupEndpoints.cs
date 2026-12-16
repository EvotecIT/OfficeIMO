using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    // The graph builder accepts only nodes as terminals. A temporary node with
    // the same bounds lets it calculate glue points before the group exists.
    private static Dictionary<string, string> MapGroupEndpoints(VisualArtifactInterchangeEnvelope envelope,
        List<VisioGraphClusterRecord> groups, List<VisioGraphNodeRecord> nodes) {
        var endpoints = new Dictionary<string, string>(StringComparer.Ordinal);
        if (envelope.Groups.Count == 0) return endpoints;
        var used = new HashSet<string>(envelope.Edges.SelectMany(edge => new[] { edge.SourceId, edge.TargetId }), StringComparer.Ordinal);
        var projected = new HashSet<string>(groups.Select(group => group.Id), StringComparer.Ordinal);
        var reserved = new HashSet<string>(envelope.Nodes.Select(node => node.Id.Trim())
            .Concat(envelope.Groups.Select(group => group.Id.Trim()))
            .Concat(envelope.Edges.Select(edge => edge.Id.Trim())), StringComparer.OrdinalIgnoreCase);
        int next = 0;
        foreach (var group in envelope.Groups) {
            if (!used.Contains(group.Id)) continue;
            string id = group.Id;
            if (projected.Contains(group.Id)) {
                do { id = "group-endpoint-" + (++next).ToString(System.Globalization.CultureInfo.InvariantCulture); }
                while (!reserved.Add(id));
            }
            endpoints.Add(group.Id, id);
            nodes.Add(new VisioGraphNodeRecord(id, string.Empty));
        }
        return endpoints;
    }

    private static void ReconnectGroupEndpoints(VisioPage page, Dictionary<string, string> endpoints, bool preserve) {
        var shapes = page.Shapes.ToDictionary(shape => shape.Id, StringComparer.Ordinal);
        var replacements = new Dictionary<VisioShape, VisioShape>();
        foreach (var pair in endpoints) {
            var anchor = shapes[pair.Value.Trim()];
            if (pair.Key == pair.Value) {
                // With groups disabled or no members, retain an invisible glue target.
                anchor.FillPattern = anchor.LinePattern = 0;
                anchor.Text = string.Empty;
                continue;
            }
            var group = shapes[pair.Key.Trim()];
            replacements.Add(anchor, group);
            if (preserve) foreach (var point in anchor.ConnectionPoints) group.ConnectionPoints.Add(point);
        }
        int routeIndex = 0;
        foreach (var connector in page.Connectors) {
            // Keep the graph builder's lane spacing when moving a terminal to its real group.
            double offset = (routeIndex++ % 7) * 0.05D;
            if (connector.From == null || connector.To == null) continue;
            bool moveStart = replacements.TryGetValue(connector.From, out var from);
            bool moveEnd = replacements.TryGetValue(connector.To, out var to);
            if (!moveStart && !moveEnd) continue;
            from ??= connector.From;
            to ??= connector.To;
            if (preserve) {
                var start = connector.FromConnectionPoint;
                var end = connector.ToConnectionPoint;
                if (moveStart) page.ReconnectConnectorStart(connector, from);
                if (moveEnd) page.ReconnectConnectorEnd(connector, to);
                connector.FromConnectionPoint = start;
                connector.ToConnectionPoint = end;
            } else if (ReferenceEquals(from, to)) {
                // RouteSelfLoop sets the bends only. Match the builder's right exit and top return.
                page.ReconnectConnector(connector, from, to, VisioSide.Right, VisioSide.Top);
                connector.RouteSelfLoop(clearance: OfficeLength.Inches(0.35D + offset));
            } else {
                // Both attachment sides were chosen relative to the temporary anchor.
                page.ReconnectConnector(connector, from, to);
                if (connector.RoutingKind == ConnectorKind.RightAngle) connector.RouteOrthogonal(offset: OfficeLength.Inches(offset));
            }
        }
        foreach (var anchor in replacements.Keys) page.ShapeList.Remove(anchor);
    }
}
