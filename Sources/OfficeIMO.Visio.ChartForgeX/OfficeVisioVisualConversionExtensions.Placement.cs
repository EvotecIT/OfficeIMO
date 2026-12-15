using global::ChartForgeX.Topology;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static bool ShouldPreserveLayout(VisualArtifactInterchangeEnvelope envelope, OfficeVisioVisualOptions options) {
        if (options.LayoutMode == OfficeVisioVisualLayoutMode.Reflow) return false;
        var projectedGroupIds = new HashSet<string>(!options.IncludeGroups || options.UseNativeShapeGroups ? Enumerable.Empty<string>() : envelope.Nodes
            .Where(node => !string.IsNullOrEmpty(node.GroupId)).Select(node => node.GroupId!), StringComparer.Ordinal);
        foreach (var edge in envelope.Edges) {
            projectedGroupIds.Add(edge.SourceId);
            projectedGroupIds.Add(edge.TargetId);
        }
        bool complete = envelope.Family == VisualArtifactInterchangeFamily.Topology &&
            envelope.Width > 0 && envelope.Height > 0 &&
            envelope.Nodes.All(node => HasBounds(node.X, node.Y, node.Width, node.Height)) &&
            envelope.Groups.Where(group => projectedGroupIds.Contains(group.Id)).All(group => HasBounds(group.X, group.Y, group.Width, group.Height));
        if (!complete && options.LayoutMode == OfficeVisioVisualLayoutMode.Preserve) {
            throw new NotSupportedException("Preserving geometry requires a topology envelope with complete node, group, and viewport bounds. Use Reflow explicitly for other inputs.");
        }
        return complete;
    }

    private static bool HasBounds(double? x, double? y, double? width, double? height) =>
        x.HasValue && y.HasValue && width > 0 && height > 0;

    private static void ApplyPreparedGeometry(
        VisualArtifactInterchangeEnvelope envelope, OfficeVisioVisualOptions options,
        List<VisioGraphNodeRecord> nodes, List<VisioGraphEdgeRecord> edges,
        List<VisioGraphClusterRecord> groups, OfficeVisioVisualConversionReport report, Dictionary<string, string> endpoints) {
        double ppi = options.PixelsPerInch, pageHeight = envelope.Height!.Value;
        var sourceNodes = envelope.Nodes.ToDictionary(node => node.Id, StringComparer.Ordinal);
        var sourceGroups = envelope.Groups.ToDictionary(group => group.Id, StringComparer.Ordinal);
        foreach (var pair in endpoints) {
            var group = sourceGroups[pair.Key];
            var bounds = new VisualArtifactInterchangeNode { Id = group.Id, X = group.X, Y = group.Y, Width = group.Width, Height = group.Height };
            sourceNodes[group.Id] = bounds;
            sourceNodes[pair.Value] = bounds;
        }
        var sourceEdges = envelope.Edges.ToDictionary(edge => edge.Id, StringComparer.Ordinal);
        foreach (var node in nodes) {
            var source = sourceNodes[node.Id];
            ReportBounds(source.X!.Value, source.Y!.Value, source.Width!.Value, source.Height!.Value, envelope, report, OfficeVisioVisualEntityKind.Node, source.Id);
            node.Placement = Placement(source.X!.Value, source.Y!.Value, source.Width!.Value, source.Height!.Value, ppi, pageHeight);
        }
        foreach (var group in groups) {
            var source = sourceGroups[group.Id];
            ReportBounds(source.X!.Value, source.Y!.Value, source.Width!.Value, source.Height!.Value, envelope, report, OfficeVisioVisualEntityKind.Group, source.Id);
            group.Placement = Placement(source.X!.Value, source.Y!.Value, source.Width!.Value, source.Height!.Value, ppi, pageHeight);
        }
        foreach (var edge in edges) {
            var source = sourceEdges[edge.Id!];
            if (source.ResolvedRoute.Count >= 2) {
                var resolved = source.ResolvedRoute.Select(point => Point(point.X, point.Y, ppi, pageHeight)).ToList();
                ReportPreservedRouteBounds(resolved, envelope, ppi, report, source.Id);
                edge.Route = new VisioGraphRoute(resolved);
                continue;
            }
            var from = sourceNodes[source.SourceId];
            var to = sourceNodes[source.TargetId];
            var waypoints = source.Topology!.Waypoints;
            var start = Endpoint(from, source.SourcePortId, source.Topology.SourcePort,
                waypoints.Count > 0 ? waypoints[0].X : to.X!.Value + to.Width!.Value / 2,
                waypoints.Count > 0 ? waypoints[0].Y : to.Y!.Value + to.Height!.Value / 2, out var startSide);
            var end = Endpoint(to, source.TargetPortId, source.Topology.TargetPort,
                waypoints.Count > 0 ? waypoints[waypoints.Count - 1].X : from.X!.Value + from.Width!.Value / 2,
                waypoints.Count > 0 ? waypoints[waypoints.Count - 1].Y : from.Y!.Value + from.Height!.Value / 2, out var endSide);
            var points = new List<VisioConnectorWaypoint> { Point(start.X, start.Y, ppi, pageHeight) };
            foreach (var point in waypoints) points.Add(Point(point.X, point.Y, ppi, pageHeight));
            if (waypoints.Count == 0 && source.SourceId == source.TargetId) {
                double right = from.X!.Value + from.Width!.Value, top = from.Y!.Value;
                if (string.IsNullOrEmpty(source.SourcePortId) && source.Topology.SourcePort == TopologyEdgePort.Auto)
                    start = (right, top + from.Height!.Value * 0.25);
                if (string.IsNullOrEmpty(source.TargetPortId) && source.Topology.TargetPort == TopologyEdgePort.Auto)
                    end = (right, top + from.Height!.Value * 0.75);
                points.Clear();
                points.Add(Point(start.X, start.Y, ppi, pageHeight));
                foreach (var bend in SelfLoopBends(from, start, end, startSide, endSide))
                    points.Add(Point(bend.X, bend.Y, ppi, pageHeight));
                report.Warn(OfficeVisioVisualDiagnosticCode.EdgePresentationNormalized, OfficeVisioVisualEntityKind.Edge, source.Id, "selfRoute",
                    "The self relationship was projected as a native loop; its computed CFX route was not present in the envelope.");
            } else if (waypoints.Count == 0 && source.Topology.Routing != TopologyEdgeRouting.Straight) {
                // Unprepared envelopes retain authored waypoints. A missing resolved route
                // requires native routing, which remains an explicit fidelity normalization.
                points.Add(Point((start.X + end.X) / 2, start.Y, ppi, pageHeight));
                points.Add(Point((start.X + end.X) / 2, end.Y, ppi, pageHeight));
                report.Warn(OfficeVisioVisualDiagnosticCode.EdgePresentationNormalized, OfficeVisioVisualEntityKind.Edge, source.Id, "computedRoute",
                    "Node bounds and attachments were preserved, but the envelope did not contain a resolved route; a native orthogonal route was used.");
            }
            points.Add(Point(end.X, end.Y, ppi, pageHeight));
            ReportPreservedRouteBounds(points, envelope, ppi, report, source.Id);
            edge.Route = new VisioGraphRoute(points);
        }
    }

    private static void ConfigurePreservedTitle(VisioGraphDiagramBuilder builder, VisualArtifactInterchangeEnvelope envelope,
        OfficeVisioVisualOptions options, IEnumerable<VisioGraphEdgeRecord> edges, IEnumerable<VisioGraphClusterRecord> groups, OfficeVisioVisualConversionReport report) {
        if (!options.IncludeTitle || !HasTitle(envelope)) return;
        double available = envelope.Nodes.Select(node => node.Y!.Value)
            .Concat(groups.Select(group => envelope.Height!.Value - (group.Placement!.PinY + group.Placement.Height / 2) * options.PixelsPerInch))
            .Concat(edges.Where(edge => edge.Route != null).SelectMany(edge => edge.Route!.Points)
                .Select(point => envelope.Height!.Value - point.Y * options.PixelsPerInch))
            .Concat(envelope.Edges.Where(edge => edge.ResolvedLabelBounds.HasValue && !string.IsNullOrWhiteSpace(CombineEdgeLabel(edge)))
                .Select(edge => edge.ResolvedLabelBounds!.Value.Y))
            .DefaultIfEmpty(envelope.Height!.Value).Min() / options.PixelsPerInch;
        const double margin = 0.16, height = 0.45, gap = 0.08;
        if (available < margin + height + gap || envelope.Width!.Value / options.PixelsPerInch < 1) {
            report.Warn(OfficeVisioVisualDiagnosticCode.TitleNotProjected, OfficeVisioVisualEntityKind.Artifact, envelope.Id, "title",
                "The preserved geometry leaves insufficient clear header space for a native title. The title remains in the source envelope and document metadata.");
            return;
        }
        builder.Margins(0.4, margin, 0.4, 0.4).Title(CombineLabel(envelope.Title, envelope.Subtitle), UniqueTitleId(envelope), height, gap);
    }

    private static void RouteComputedConnectors(VisioPage page, VisualArtifactInterchangeEnvelope envelope, OfficeVisioVisualConversionReport report) {
        var computed = new HashSet<string>(envelope.Edges.Where(edge => edge.ResolvedRoute.Count < 2 && edge.Topology!.Waypoints.Count == 0 &&
            edge.SourceId != edge.TargetId && edge.Topology.Routing != TopologyEdgeRouting.Straight).Select(edge => edge.Id), StringComparer.Ordinal);
        foreach (var connector in page.Connectors.Where(connector => computed.Contains(connector.Id))) {
            connector.RouteOrthogonalAroundShapes(page.Shapes, new VisioConnectorRoutingOptions { IncludeDiagramAdornments = true });
            if (connector.Waypoints.Any(point => point.X < 0 || point.Y < 0 || point.X > page.Width.ToInches() || point.Y > page.Height.ToInches()))
                report.Warn(OfficeVisioVisualDiagnosticCode.GeometryOutsidePage, OfficeVisioVisualEntityKind.Edge, connector.Id, "route",
                    "The normalized obstacle route extends beyond the declared page.");
        }
    }

    private static void ValidatePreservedLabels(VisioPage page, VisualArtifactInterchangeEnvelope envelope,
        OfficeVisioVisualOptions options, OfficeVisioVisualConversionReport report) {
        var title = options.IncludeTitle && HasTitle(envelope)
            ? page.Shapes.FirstOrDefault(shape => shape.Id == UniqueTitleId(envelope)) : null;
        if (title != null) {
            var contentIds = new HashSet<string>(envelope.Nodes.Select(node => node.Id)
                .Concat(envelope.Groups.Select(group => group.Id)), StringComparer.Ordinal);
            double contentTop = page.Shapes.Where(shape => contentIds.Contains(shape.Id))
                .Select(shape => shape.GetShapeBounds().Top.ToInches())
                .Concat(page.Connectors.Select(connector => connector.GetConnectorContentBounds())
                    .Where(bounds => !bounds.IsEmpty).Select(bounds => bounds.Top.ToInches()))
                .DefaultIfEmpty(0).Max();
            var titleBounds = title.GetShapeBounds();
            if (titleBounds.Left.ToInches() < 0 || titleBounds.Bottom.ToInches() < 0 || titleBounds.Right.ToInches() > page.Width.ToInches() || titleBounds.Top.ToInches() > page.Height.ToInches() ||
                contentTop > titleBounds.Bottom.ToInches() - 0.08) {
                page.Shapes.Remove(title);
                report.Warn(OfficeVisioVisualDiagnosticCode.TitleNotProjected, OfficeVisioVisualEntityKind.Artifact, envelope.Id, "title",
                    "The measured native title does not fit the preserved page's clear header space. The title remains in the source envelope and document metadata.");
            }
        }
        foreach (var connector in page.Connectors) {
            var bounds = connector.GetLabelBounds();
            if (bounds.IsEmpty) continue;
            if (bounds.Left.ToInches() < 0 || bounds.Bottom.ToInches() < 0 || bounds.Right.ToInches() > page.Width.ToInches() || bounds.Top.ToInches() > page.Height.ToInches())
                report.Warn(OfficeVisioVisualDiagnosticCode.GeometryOutsidePage, OfficeVisioVisualEntityKind.Edge, connector.Id, "labelBounds",
                    "The native connector label extends beyond the declared page.");
        }
    }

    private static void ReportBounds(double x, double y, double width, double height,
        VisualArtifactInterchangeEnvelope envelope, OfficeVisioVisualConversionReport report,
        OfficeVisioVisualEntityKind kind, string id) {
        if (x < 0 || y < 0 || x + width > envelope.Width || y + height > envelope.Height)
            report.Warn(OfficeVisioVisualDiagnosticCode.GeometryOutsidePage, kind, id, "bounds",
                "Preserved bounds extend beyond the declared page. Increase the source viewport or use Reflow.");
    }

    private static VisioGraphPlacement Placement(double x, double y, double width, double height, double ppi, double pageHeight) =>
        new((x + width / 2) / ppi, (pageHeight - y - height / 2) / ppi, width / ppi, height / ppi);

    private static VisioConnectorWaypoint Point(double x, double y, double ppi, double pageHeight) => new(x / ppi, (pageHeight - y) / ppi);

    // Project each terminal outwards, then walk the expanded rectangle between those sides.
    // Called only for an unprepared loop without authored waypoints.
    private static IEnumerable<(double X, double Y)> SelfLoopBends(VisualArtifactInterchangeNode node,
        (double X, double Y) start, (double X, double Y) end, TopologyEdgePort from, TopologyEdgePort to) {
        const double gap = 32;
        double left = node.X!.Value - gap, right = node.X.Value + node.Width!.Value + gap;
        double top = node.Y!.Value - gap, bottom = node.Y.Value + node.Height!.Value + gap;
        bool Horizontal(TopologyEdgePort side) => side != TopologyEdgePort.Top && side != TopologyEdgePort.Bottom;
        (double X, double Y) Outside((double X, double Y) point, TopologyEdgePort side) => side switch {
            TopologyEdgePort.Top => (point.X, top),
            TopologyEdgePort.Bottom => (point.X, bottom),
            TopologyEdgePort.Left => (left, point.Y),
            _ => (right, point.Y)
        };
        var a = Outside(start, from);
        var b = Outside(end, to);
        yield return a;
        if (Horizontal(from) != Horizontal(to)) {
            yield return Horizontal(from) ? (a.X, b.Y) : (b.X, a.Y);
        } else if (Horizontal(from) && a.X != b.X) {
            yield return (a.X, top);
            yield return (b.X, top);
        } else if (!Horizontal(from) && a.Y != b.Y) {
            yield return (right, a.Y);
            yield return (right, b.Y);
        } else if (a == b) {
            // A single named port can serve both ends. Leave a visible loop at the port.
            if (Horizontal(from)) {
                yield return (a.X, top);
                yield return (end.X, top);
            } else {
                yield return (right, a.Y);
                yield return (right, end.Y);
            }
            yield break;
        }
        yield return b;
    }

    private static (double X, double Y) Endpoint(VisualArtifactInterchangeNode node, string? portId, TopologyEdgePort side,
        double towardX, double towardY, out TopologyEdgePort resolvedSide) {
        double x = node.X!.Value, y = node.Y!.Value, width = node.Width!.Value, height = node.Height!.Value, offset = 0.5;
        if (!string.IsNullOrWhiteSpace(portId)) {
            var port = node.Ports.Single(item => item.Id == portId);
            side = port.Side; offset = port.Offset;
        }
        resolvedSide = side;
        return side switch {
            TopologyEdgePort.Top => (x + width * offset, y),
            TopologyEdgePort.Bottom => (x + width * offset, y + height),
            TopologyEdgePort.Left => (x, y + height * offset),
            TopologyEdgePort.Right => (x + width, y + height * offset),
            _ => RectangleEndpoint(x, y, width, height, towardX, towardY)
        };
    }

    private static (double X, double Y) RectangleEndpoint(double x, double y, double width, double height, double towardX, double towardY) {
        double cx = x + width / 2, cy = y + height / 2, dx = towardX - cx, dy = towardY - cy;
        if (Math.Abs(dx) + Math.Abs(dy) < 1e-9) return (x + width, cy);
        double scale = 1 / Math.Max(Math.Abs(dx) / (width / 2), Math.Abs(dy) / (height / 2));
        return (cx + dx * scale, cy + dy * scale);
    }

    private static void EnforceFidelity(OfficeVisioVisualConversionReport report, OfficeVisioVisualOptions options) {
        if (report.NativeDiagnostics.Any(item => options.RejectedDiagnostics.Contains(item.Code) ||
            options.RequireLossless && item.Severity == OfficeVisioVisualDiagnosticSeverity.Warning)) {
            throw new OfficeVisioVisualFidelityException(report);
        }
    }
}

/// <summary>A native projection did not satisfy the caller's fidelity policy. No document was saved.</summary>
public sealed class OfficeVisioVisualFidelityException : InvalidOperationException {
    internal OfficeVisioVisualFidelityException(OfficeVisioVisualConversionReport report) : base("Native Visio conversion did not satisfy the requested fidelity policy. Inspect Report.Diagnostics for details.") { Report = report; }
    /// <summary>Gets all diagnostics collected before the policy rejected the result.</summary>
    public OfficeVisioVisualConversionReport Report { get; }
}
