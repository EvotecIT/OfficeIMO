using global::ChartForgeX;
using ChartForgeX.Topology;
using ChartForgeX.Primitives;
using ChartForgeX.Themes;
using ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Tests;

public sealed partial class OfficeVisioVisualIntegrationTests {
    [Theory]
    [InlineData(0, OfficeVisioVisualDiagnosticCode.GeometryOutsidePage)]
    [InlineData(70, OfficeVisioVisualDiagnosticCode.TitleNotProjected)]
    public void PreservedLabelBoundsParticipateInFidelityAndTitleClearance(double y, OfficeVisioVisualDiagnosticCode code) {
        var envelope = PlacementEnvelope();
        envelope.Title = "Services";
        foreach (var node in envelope.Nodes) node.Y = y;
        envelope.Edges[0].Label = "Relationship";
        envelope.Edges[0].Topology!.Waypoints.Clear();
        var options = new OfficeVisioVisualOptions { PixelsPerInch = 100 };
        var result = envelope.ToOfficeVisio(options);
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == code);
        Assert.DoesNotContain(result.Page.Shapes, shape => shape.Text == "Services");
        options.RejectedDiagnostics.Add(code);
        Assert.Throws<OfficeVisioVisualFidelityException>(() => envelope.ToOfficeVisio(options));
    }

    [Fact]
    public void PreservedGroupCaptionStaysInsideTopBoundaryThroughSave() {
        var envelope = PlacementEnvelope();
        envelope.Groups.Add(new VisualArtifactInterchangeGroup {
            Id = "zone", Label = "Top boundary", Kind = "TopologyGroup",
            Role = VisualArtifactInterchangeGroupRole.TopologyGroup,
            X = 0, Y = 0, Width = 400, Height = 250,
            Topology = new VisualArtifactInterchangeTopologyGroup()
        });
        envelope.Nodes[0].GroupId = "zone";
        var result = envelope.ToOfficeVisio(new OfficeVisioVisualOptions { PixelsPerInch = 100 });
        void Check(VisioPage page) {
            var caption = page.Shapes.Single(shape => shape.Text == "Top boundary");
            Assert.InRange(caption.PinY.ToInches() + caption.Height.ToInches() / 2, 0, page.Height.ToInches());
            Assert.InRange(caption.PinX.ToInches() - caption.Width.ToInches() / 2, 0, 4);
            Assert.InRange(caption.PinX.ToInches() + caption.Width.ToInches() / 2, 0, 4);
        }
        Check(result.Page);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
        try {
            result.Document.Save(path);
            Check(VisioDocument.Load(path).Pages[0]);
        } finally { if (File.Exists(path)) File.Delete(path); }
    }

    [Fact]
    public void AuthoredLaneHeaderReportsItsVisioPresentationLoss() {
        var envelope = PlacementEnvelope();
        envelope.Topology = new VisualArtifactInterchangeTopologyArtifact { LayoutMode = TopologyLayoutMode.Manual };
        envelope.Groups.Add(new VisualArtifactInterchangeGroup {
            Id = "lane", Label = "Dispatch", Kind = "TopologyGroup",
            Role = VisualArtifactInterchangeGroupRole.TopologyGroup,
            X = 0, Y = 0, Width = 400, Height = 250,
            Topology = new VisualArtifactInterchangeTopologyGroup {
                HeaderBand = new TopologyGroupHeaderBand(32, onLeft: true, fill: ChartColor.Black)
            }
        });
        envelope.Nodes[0].GroupId = "lane";
        var options = new OfficeVisioVisualOptions { PixelsPerInch = 100 };
        var result = envelope.ToOfficeVisio(options);
        Assert.True(result.Report.AllProjectedObjectsEditable);
        var reopened = VisioDocument.Load(new MemoryStream(result.Document.ToBytes()));
        Assert.Contains(Assert.Single(reopened.Pages).Shapes, shape => shape.Text == "Dispatch");

        var diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Feature == "headerBand");
        Assert.Equal(OfficeVisioVisualDiagnosticCode.PresentationNotProjected, diagnostic.Code);
        Assert.Equal(OfficeVisioVisualEntityKind.Group, diagnostic.EntityKind);
        Assert.Equal("lane", diagnostic.EntityId);

        options.RejectedDiagnostics.Add(diagnostic.Code);
        var rejected = Assert.Throws<OfficeVisioVisualFidelityException>(() => envelope.ToOfficeVisio(options));
        Assert.Contains(rejected.Report.NativeDiagnostics, item => item.Feature == "headerBand" && item.EntityId == "lane");
    }

    [Fact]
    public void GeneratedSelfRouteReservesItsHeaderSpace() {
        var envelope = PlacementEnvelope();
        envelope.Title = "Services";
        envelope.Nodes[0].Y = 80;
        var edge = envelope.Edges[0];
        edge.TargetId = "api";
        edge.TargetPortId = edge.SourcePortId;
        edge.Topology!.Waypoints.Clear();
        var result = envelope.ToOfficeVisio(new OfficeVisioVisualOptions { PixelsPerInch = 96 });
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == OfficeVisioVisualDiagnosticCode.TitleNotProjected);
        Assert.DoesNotContain(result.Page.Shapes, shape => shape.Text == "Services");
    }

    [Fact]
    public void ThemeLossesIdentifyTheArtifactInsteadOfANode() {
        TopologyChart chart = TopologyChart.Create().ThemeMode(ThemeMode.Light).AddNode("service", "Service", 100, 100);
        chart.Theme(theme => theme.Light.Foreground = ChartColor.FromRgba(1, 2, 3, 128));
        var envelope = chart.ToVisualArtifact().ToInterchangeEnvelope();
        var result = envelope.ToOfficeVisio();
        var losses = result.Report.NativeDiagnostics.Where(item => item.Code == OfficeVisioVisualDiagnosticCode.ColorNotProjected).ToArray();
        Assert.NotEmpty(losses);
        Assert.All(losses, item => {
            Assert.Equal(OfficeVisioVisualEntityKind.Artifact, item.EntityKind);
            Assert.Equal(envelope.Id, item.EntityId);
        });
    }

    [Fact]
    public void RejectedTypedProjectionIncludesAllRequestedFeatureLosses() {
        TopologyChart chart = TopologyChart.Create().ThemeMode(ThemeMode.Light).AddAutoNode("service", "Service");
        var artifact = chart.ToVisualArtifact().AddWatermarks(VisualWatermark.FromText("CONFIDENTIAL"));
        var error = Assert.Throws<OfficeVisioVisualFidelityException>(() => artifact.ToOfficeVisio(
            new OfficeVisioVisualOptions { RequireLossless = true }));
        Assert.Contains(error.Report.NativeDiagnostics, item => item.Code == OfficeVisioVisualDiagnosticCode.WatermarkNotProjected);
        Assert.Contains(error.Report.NativeDiagnostics, item => item.Code != OfficeVisioVisualDiagnosticCode.WatermarkNotProjected);
    }
}
