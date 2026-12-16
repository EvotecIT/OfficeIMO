using global::ChartForgeX.Primitives;
using global::ChartForgeX.Topology;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Tests;

public sealed partial class OfficeVisioVisualIntegrationTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ReflowedGroupAndNodeUseFacingSidesOnReload(bool reverse) {
        var envelope = TopologyEnvelope("grid", TopologyLayoutMode.Matrix);
        for (int i = 0; i < 6; i++) envelope.Nodes.Add(TopologyNode("node-" + i, "Node " + i));
        envelope.Nodes[0].GroupId = "group";
        envelope.Groups.Add(new VisualArtifactInterchangeGroup {
            Id = "group", Kind = "TopologyGroup", Role = VisualArtifactInterchangeGroupRole.TopologyGroup,
            Topology = new VisualArtifactInterchangeTopologyGroup()
        });
        var edge = TopologyEdge("link", VisualLinkDirection.Forward);
        edge.SourceId = reverse ? "node-3" : "group";
        edge.TargetId = reverse ? "group" : "node-3";
        envelope.Edges.Add(edge);
        var result = envelope.ToVisio(new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Reflow });
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
        var link = Assert.Single(page.Connectors);
        var node = page.GetShape("node-3")!;
        var group = page.GetShape("group")!;
        Assert.True(group.PinY.ToInches() > node.PinY.ToInches());
        Assert.Equal(node.PinY.ToInches() + node.Height.ToInches() / 2, (reverse ? link.StartY : link.EndY).ToInches(), 6);
        Assert.Equal(group.PinY.ToInches() - group.Height.ToInches() / 2, (reverse ? link.EndY : link.StartY).ToInches(), 6);
    }

    [Fact]
    public void PreservedGroupLoopsStayOutsideEveryPairOfSides() {
        var sides = new[] { TopologyEdgePort.Left, TopologyEdgePort.Top, TopologyEdgePort.Right, TopologyEdgePort.Bottom };
        foreach (var from in sides) foreach (var to in sides) {
            var envelope = GroupEndpointEnvelope();
            var edge = envelope.Edges[0];
            edge.TargetId = edge.SourceId;
            edge.Topology!.Waypoints.Clear();
            edge.Topology.SourcePort = from;
            edge.Topology.TargetPort = to;
            var result = envelope.ToVisio(new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve });
            var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
            var loop = Assert.Single(page.Connectors);
            var group = page.GetShape("api-container")!;
            double x = group.PinX.ToInches(), y = group.PinY.ToInches();
            double w = group.Width.ToInches() / 2, h = group.Height.ToInches() / 2;
            var points = loop.Waypoints.Select(point => (X: point.X.ToInches(), Y: point.Y.ToInches())).Prepend((X: loop.StartX.ToInches(), Y: loop.StartY.ToInches()))
                .Append((X: loop.EndX.ToInches(), Y: loop.EndY.ToInches())).ToArray();
            Assert.True(points.Length >= 4);
            for (int i = 1; i < points.Length; i++) {
                var a = points[i - 1];
                var b = points[i];
                Assert.True(Math.Abs(a.X - b.X) < 1e-6 || Math.Abs(a.Y - b.Y) < 1e-6);
                Assert.True(Math.Max(a.X, b.X) <= x - w + 1e-6 || Math.Min(a.X, b.X) >= x + w - 1e-6 ||
                    Math.Max(a.Y, b.Y) <= y - h + 1e-6 || Math.Min(a.Y, b.Y) >= y + h - 1e-6, $"{from} to {to}: {a} to {b}");
            }
        }
    }
}
