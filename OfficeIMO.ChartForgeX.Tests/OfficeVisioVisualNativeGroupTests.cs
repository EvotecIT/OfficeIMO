using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.ChartForgeX.Tests;

public sealed partial class OfficeVisioVisualIntegrationTests {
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
        var options = new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve, PixelsPerInch = 100D };
        var defaultResult = envelope.ToOfficeVisio(options);
        Assert.Empty(defaultResult.Page.GetShape("inner").Children);
        Assert.Null(defaultResult.Page.GetShape("api").Parent);

        options.UseNativeShapeGroups = true;
        var result = envelope.ToOfficeVisio(options);
        Assert.DoesNotContain(result.Report.NativeDiagnostics, item => item.Code == OfficeVisioVisualDiagnosticCode.GroupNotProjected);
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
        Assert.Equal(OfficeColor.FromRgb(3, 105, 161), inner.Children[0].LineColor);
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
        Assert.Same(member, connector.From);
        Assert.Same(page.GetShape("database"), connector.To);
        Assert.Collection(connector.Waypoints,
            point => { Assert.Equal(4D, point.X, 6); Assert.Equal(6.75D, point.Y, 6); },
            point => { Assert.Equal(4D, point.X, 6); Assert.Equal(3.5D, point.Y, 6); });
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

        var result = envelope.ToOfficeVisio(options);
        Assert.Null(result.Page.GetShape("api").Parent);
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == OfficeVisioVisualDiagnosticCode.GroupNotProjected &&
            item.Feature == feature && item.Severity == OfficeVisioVisualDiagnosticSeverity.Warning);
        options.RejectedDiagnostics.Add(OfficeVisioVisualDiagnosticCode.GroupNotProjected);
        Assert.Throws<OfficeVisioVisualFidelityException>(() => envelope.ToOfficeVisio(options));
    }
}
