using ChartForgeX.Primitives;
using ChartForgeX.Rendering;
using ChartForgeX.Topology;
using ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Tests;

public sealed partial class OfficeVisioVisualIntegrationTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PreparedTopologyRetainsResolvedRoutesLabelsAndViewportThroughSave(bool jsonIngress) {
        var chart = TopologyChart.Create().Viewport(new TopologyViewport(640, 400));
        chart.LayoutMode = TopologyLayoutMode.Manual;
        chart.Nodes.Add(new TopologyNode { Id = "api", Label = "API", X = 40, Y = 100, Width = 120, Height = 64 });
        chart.Nodes.Add(new TopologyNode { Id = "worker", Label = "Worker", X = 380, Y = 240, Width = 120, Height = 64 });
        chart.Edges.Add(new TopologyEdge { Id = "request", SourceNodeId = "api", TargetNodeId = "worker", Label = "Request", Routing = TopologyEdgeRouting.ObstacleAvoidingOrthogonal });
        var prepared = chart.Prepare(new VisualRenderContext(
            layout: new VisualLayoutOptions(new VisualSize(640, 400)), frame: new VisualFrame(showLegend: false)));
        var artifact = prepared.ToArtifact("prepared-topology", VisualArtifactKind.Topology);
        var envelope = artifact.ToInterchangeEnvelope();
        var edge = Assert.Single(envelope.Edges);
        Assert.Empty(edge.Topology!.Waypoints);
        Assert.True(edge.ResolvedRoute.Count >= 2);
        Assert.NotNull(edge.ResolvedLabelBounds);
        var options = new OfficeVisioVisualOptions { Dpi = 144, LayoutMode = OfficeVisioVisualLayoutMode.Preserve };
        var result = jsonIngress ? VisualArtifactInterchangeEnvelope.FromUtf8Json(artifact.ToInterchangeUtf8Json()).ToVisio(options) : artifact.ToVisio(options);
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.LayoutRecomputed ||
            item.Feature() == "computedRoute" || item.Feature() == "selfRoute");

        void Check(VisioPage page) {
            double ppi = options.Dpi;
            Assert.Equal(envelope.Width!.Value / ppi, page.Width.ToInches(), 6);
            Assert.Equal(envelope.Height!.Value / ppi, page.Height.ToInches(), 6);
            foreach (var source in envelope.Nodes) {
                var shape = page.Shapes.Single(item => item.Id == source.Id);
                Assert.Equal((source.X!.Value + source.Width!.Value / 2) / ppi, shape.PinX.ToInches(), 6);
                Assert.Equal((envelope.Height.Value - source.Y!.Value - source.Height!.Value / 2) / ppi, shape.PinY.ToInches(), 6);
                Assert.Equal(source.Width.Value / ppi, shape.Width.ToInches(), 6);
                Assert.Equal(source.Height.Value / ppi, shape.Height.ToInches(), 6);
            }
            var connector = Assert.Single(page.Connectors);
            Assert.NotNull(connector.StartShape);
            Assert.NotNull(connector.EndShape);
            Assert.Equal(VisioConnectorRerouteBehavior.Never, connector.RerouteBehavior);
            Assert.Equal(edge.ResolvedRoute.Count - 2, connector.Waypoints.Count);
            var first = edge.ResolvedRoute[0];
            Assert.Equal(first.X / ppi - connector.StartShape.PinX.ToInches() + connector.StartShape.Width.ToInches() / 2, connector.StartConnectionPoint!.X.ToInches(), 6);
            Assert.Equal((envelope.Height.Value - first.Y) / ppi - connector.StartShape.PinY.ToInches() + connector.StartShape.Height.ToInches() / 2, connector.StartConnectionPoint.Y.ToInches(), 6);
            var last = edge.ResolvedRoute[edge.ResolvedRoute.Count - 1];
            Assert.Equal(last.X / ppi - connector.EndShape.PinX.ToInches() + connector.EndShape.Width.ToInches() / 2, connector.EndConnectionPoint!.X.ToInches(), 6);
            Assert.Equal((envelope.Height.Value - last.Y) / ppi - connector.EndShape.PinY.ToInches() + connector.EndShape.Height.ToInches() / 2, connector.EndConnectionPoint.Y.ToInches(), 6);
            for (int index = 0; index < connector.Waypoints.Count; index++) {
                Assert.Equal(edge.ResolvedRoute[index + 1].X / ppi, connector.Waypoints[index].X.ToInches(), 6);
                Assert.Equal((envelope.Height.Value - edge.ResolvedRoute[index + 1].Y) / ppi, connector.Waypoints[index].Y.ToInches(), 6);
            }
            var label = edge.ResolvedLabelBounds!.Value;
            var bounds = connector.GetLabelBounds();
            Assert.Equal(OfficeLength.Inches(label.X / ppi), bounds.Left);
            Assert.Equal(OfficeLength.Inches((envelope.Height.Value - label.Y - label.Height) / ppi), bounds.Bottom);
            Assert.Equal(OfficeLength.Inches((label.X + label.Width) / ppi), bounds.Right);
            Assert.Equal(OfficeLength.Inches((envelope.Height.Value - label.Y) / ppi), bounds.Top);
        }

        Check(result.Page);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
        try {
            result.Document.Save(path);
            Assert.Empty(VisioValidator.Validate(path));
            Check(VisioDocument.Load(path).Pages[0]);
        } finally { if (File.Exists(path)) File.Delete(path); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PreparedFlowAndSequenceRemainEditableAndReportNativeReflowThroughSave(bool sequence) {
        PreparedVisual prepared;
        if (sequence) {
            var source = SequenceArtifact.Create("sequence").Width(640).Height(400)
                .AddParticipant("api", "API").AddParticipant("worker", "Worker").AddMessage("api", "worker", "Request");
            prepared = source.Prepare(new VisualRenderContext(
                layout: new VisualLayoutOptions(new VisualSize(640, 400)), frame: new VisualFrame(showLegend: false)));
        } else {
            var source = FlowArtifact.Create("flow").AddLane("team", "Team")
                .AddStep("api", "API", FlowArtifactStepKind.Start, "team")
                .AddStep("worker", "Worker", FlowArtifactStepKind.Decision, "team").AddConnector("api", "worker", "Request");
            prepared = source.Prepare(new VisualRenderContext(
                layout: new VisualLayoutOptions(new VisualSize(640, 400)), frame: new VisualFrame(showLegend: false)));
        }
        var artifact = prepared.ToArtifact(sequence ? "prepared-sequence" : "prepared-flow",
            sequence ? VisualArtifactKind.Sequence : VisualArtifactKind.Flow);
        var result = VisualArtifactInterchangeEnvelope.FromUtf8Json(artifact.ToInterchangeUtf8Json()).ToVisio(new OfficeVisioVisualOptions { UseNaturalPageSize = true });
        Assert.True(result.Report.AllProjectedObjectsEditable);
        Assert.Contains(result.Report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.LayoutRecomputed);
        Assert.Throws<NotSupportedException>(() => artifact.ToVisio(new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve }));
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
        try {
            result.Document.Save(path);
            Assert.Empty(VisioValidator.Validate(path));
            var page = VisioDocument.Load(path).Pages[0];
            Assert.Contains(page.Shapes, shape => (sequence ? shape.GetShapeDataValue("CFX.Id") : shape.Id) == "api");
            Assert.Contains(page.Shapes, shape => (sequence ? shape.GetShapeDataValue("CFX.Id") : shape.Id) == "worker");
            Assert.Contains(page.Connectors, connector => connector.Label == "Request");
        } finally { if (File.Exists(path)) File.Delete(path); }
    }
}
