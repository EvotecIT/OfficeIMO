using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Tests;

public sealed partial class OfficeVisioVisualIntegrationTests {
    [Theory]
    [InlineData(true, false, false)]
    [InlineData(true, true, true)]
    [InlineData(false, false, false)]
    [InlineData(true, false, false, true)]
    public void ConnectorsStayGluedToGroupShellsOnReload(bool includeGroups, bool nativeGroups, bool resolved, bool reflow = false) {
        var envelope = GroupEndpointEnvelope();
        var edge = envelope.Edges[0];
        if (resolved) {
            edge.ResolvedRoute.Add(new VisualArtifactInterchangePoint { X = 320, Y = 125 });
            edge.ResolvedRoute.Add(new VisualArtifactInterchangePoint { X = 400, Y = 125 });
            edge.ResolvedRoute.Add(new VisualArtifactInterchangePoint { X = 400, Y = 450 });
            edge.ResolvedRoute.Add(new VisualArtifactInterchangePoint { X = 580, Y = 450 });
        }
        var result = envelope.ToVisio(new OfficeVisioVisualOptions {
            LayoutMode = reflow ? OfficeVisioVisualLayoutMode.Reflow : OfficeVisioVisualLayoutMode.Preserve, IncludeGroups = includeGroups,
            UseNativeShapeGroups = nativeGroups, Dpi = 100
        });
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
        var connector = Assert.Single(page.Connectors);
        Assert.Same(page.GetShape("api-container"), connector.StartShape);
        Assert.Same(page.GetShape("database-container"), connector.EndShape);
        Assert.DoesNotContain(page.Shapes, item => item.Id.StartsWith("group-endpoint-", StringComparison.Ordinal));
        Assert.Equal(2, connector.Waypoints.Count);
        if (resolved) {
            Assert.Equal(2.4, connector.StartConnectionPoint!.X.ToInches(), 6);
            Assert.Equal(.95, connector.StartConnectionPoint.Y.ToInches(), 6);
        }
        if (reflow) {
            var saved = connector.Waypoints.Select(point => (point.X, point.Y)).ToArray();
            connector.RouteOrthogonal();
            for (var index = 0; index < saved.Length; index++) {
                Assert.Equal(connector.Waypoints[index].X.ToInches(), saved[index].X.ToInches(), 6);
                Assert.Equal(connector.Waypoints[index].Y.ToInches(), saved[index].Y.ToInches(), 6);
            }
        }
        if (!includeGroups) Assert.Equal(0, connector.StartShape!.NativeLinePattern);
    }

    [Fact]
    public void ReflowedGroupSelfLoopLeavesTheRightSideAndReturnsToTheTopAfterReload() {
        var envelope = GroupEndpointEnvelope();
        var edge = envelope.Edges[0];
        edge.TargetId = edge.SourceId;
        edge.Topology!.Waypoints.Clear();
        var result = envelope.ToVisio(new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Reflow });
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
        var group = page.GetShape("api-container")!;
        var loop = Assert.Single(page.Connectors);
        Assert.Same(group, loop.StartShape);
        Assert.Same(group, loop.EndShape);
        Assert.Equal(group.Width.ToInches(), loop.StartConnectionPoint!.X.ToInches(), 6);
        Assert.Equal(group.Height.ToInches() / 2, loop.StartConnectionPoint.Y.ToInches(), 6);
        Assert.Equal(group.Width.ToInches() / 2, loop.EndConnectionPoint!.X.ToInches(), 6);
        Assert.Equal(group.Height.ToInches(), loop.EndConnectionPoint.Y.ToInches(), 6);
        Assert.Equal(3, loop.Waypoints.Count);
        Assert.Equal(group.PinY.ToInches(), loop.Waypoints[0].Y.ToInches(), 6);
        Assert.Equal(group.PinX.ToInches(), loop.Waypoints[2].X.ToInches(), 6);
    }

    private static VisualArtifactInterchangeEnvelope GroupEndpointEnvelope() {
        var envelope = PlacementEnvelope();
        foreach (var node in envelope.Nodes) {
            node.GroupId = node.Id + "-container";
            envelope.Groups.Add(new VisualArtifactInterchangeGroup {
                Id = node.GroupId, Kind = "TopologyGroup", Role = VisualArtifactInterchangeGroupRole.TopologyGroup,
                X = node.X - 20, Y = node.Y - 20, Width = node.Width + 40, Height = node.Height + 40,
                Topology = new VisualArtifactInterchangeTopologyGroup()
            });
        }
        var edge = envelope.Edges[0];
        edge.SourceId = "api-container";
        edge.SourcePortId = null;
        edge.TargetId = "database-container";
        return envelope;
    }

    [Fact]
    public void PreparedNativeGroupsRetainNestedMembershipWorldPositionsAndConnectorThroughSave() {
        var envelope = PlacementEnvelope();
        envelope.Groups.Add(new VisualArtifactInterchangeGroup {
            Id = "inner", Label = "Inner caption", Kind = "TopologyGroup",
            Role = VisualArtifactInterchangeGroupRole.TopologyGroup,
            X = 80, Y = 80, Width = 320, Height = 180, BackgroundColor = "#e0f2fe", BorderColor = "#0369a1",
            Topology = new VisualArtifactInterchangeTopologyGroup { ParentGroupId = "outer" }
        });
        envelope.Groups.Add(new VisualArtifactInterchangeGroup {
            Id = "outer", Label = "Outer caption", Kind = "TopologyGroup",
            Role = VisualArtifactInterchangeGroupRole.TopologyGroup,
            X = 60, Y = 50, Width = 400, Height = 350, BackgroundColor = "none", BorderColor = "none",
            Topology = new VisualArtifactInterchangeTopologyGroup()
        });
        envelope.Nodes[0].GroupId = "inner";
        var options = new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve, Dpi = 100D };
        var defaultResult = envelope.ToVisio(options);
        Assert.Empty(defaultResult.Page.GetShape("inner")!.Children);
        Assert.Null(defaultResult.Page.GetShape("api")!.Parent);

        options.UseNativeShapeGroups = true;
        var result = envelope.ToVisio(options);
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.GroupNotProjected);
        byte[] bytes = result.Document.ToBytes();
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(bytes)).Pages);

        var outer = Assert.Single(page.Shapes, item => item.Id == "outer");
        var inner = Assert.Single(outer.Children, item => item.Id == "inner");
        Assert.Equal("Group", outer.Type);
        Assert.Equal("Group", inner.Type);
        Assert.Same(outer, inner.Parent);
        var member = Assert.Single(inner.Children, item => item.Id == "api");
        Assert.Same(inner, member.Parent);
        Assert.Equal("API", member.Text);
        Assert.Equal("TopologyGroup", inner.GetShapeDataValue("CFX.Role"));
        Assert.Equal(2, outer.Children.Count);
        Assert.Contains(outer.Children, item => item.Text == "Outer caption");
        Assert.Contains(inner.Children, item => item.Text == "Inner caption");
        Assert.Equal(OfficeColor.FromRgb(224, 242, 254), inner.Children[0].FillColor);
        Assert.Equal(OfficeColor.FromRgb(3, 105, 161), inner.Children[0].StrokeColor);
        Assert.Equal("Rectangle", inner.Children[0].MasterNameU);
        Assert.DoesNotContain(page.Shapes, item => item.Id == "inner" || item.Id == "api");

        Assert.Equal(2.6D, outer.PinX.ToInches(), 6);
        Assert.Equal(5.75D, outer.PinY.ToInches(), 6);
        Assert.Equal(1.8D, inner.PinX.ToInches(), 6);
        Assert.Equal(2.3D, inner.PinY.ToInches(), 6);
        Assert.Equal(1.2D, member.PinX.ToInches(), 6);
        Assert.Equal(1.1D, member.PinY.ToInches(), 6);
        Assert.Equal(2D, outer.PinX.ToInches() - outer.Width.ToInches() / 2 + inner.PinX.ToInches() -
            inner.Width.ToInches() / 2 + member.PinX.ToInches(), 6);
        Assert.Equal(6.5D, outer.PinY.ToInches() - outer.Height.ToInches() / 2 + inner.PinY.ToInches() -
            inner.Height.ToInches() / 2 + member.PinY.ToInches(), 6);

        var connector = Assert.Single(page.Connectors);
        Assert.Same(member, connector.StartShape);
        Assert.Same(page.GetShape("database"), connector.EndShape);
        Assert.Collection(connector.Waypoints,
            point => { Assert.Equal(4D, point.X.ToInches(), 6); Assert.Equal(6.75D, point.Y.ToInches(), 6); },
            point => { Assert.Equal(4D, point.X.ToInches(), 6); Assert.Equal(3.5D, point.Y.ToInches(), 6); });
    }

    [Theory]
    [InlineData(true, "nativeShapeGroups")]
    [InlineData(false, "nativeShapeGroupGeometry")]
    public void NativeGroupingReportsFallbackWhenMembershipCannotBePreserved(bool reflow, string feature) {
        var envelope = PlacementEnvelope();
        envelope.Groups.Add(new VisualArtifactInterchangeGroup {
            Id = "unplaced", Kind = "TopologyGroup", Role = VisualArtifactInterchangeGroupRole.TopologyGroup,
            Topology = new VisualArtifactInterchangeTopologyGroup()
        });
        envelope.Nodes[0].GroupId = "unplaced";
        var options = new OfficeVisioVisualOptions {
            UseNativeShapeGroups = true,
            LayoutMode = reflow ? OfficeVisioVisualLayoutMode.Reflow : OfficeVisioVisualLayoutMode.Preserve
        };

        var result = envelope.ToVisio(options);
        Assert.Null(result.Page.GetShape("api")!.Parent);
        Assert.Contains(result.Report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.GroupNotProjected &&
            item.Feature() == feature && item.Severity == OfficeDiagnosticSeverity.Warning);
        options.LossPolicy = OfficeLossPolicy.Fail;
        Assert.Throws<OfficeConversionException>(() => envelope.ToVisio(options));
    }
}
