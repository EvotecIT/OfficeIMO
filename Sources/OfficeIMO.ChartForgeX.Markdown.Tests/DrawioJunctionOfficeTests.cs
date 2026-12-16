using global::ChartForgeX.Drawio;
using OfficeIMO.Visio;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Markdown.Tests;

public sealed class DrawioJunctionOfficeTests {
    [Fact]
    public void DatabaseStencilRetainsItsCapAndCaptionAfterSave() {
        var result = DrawioDocument.Parse("""
            <mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
            <mxCell id="data" vertex="1" parent="1" value="Data" style="shape=mxgraph.flowchart.database;fontSize=16;fontStyle=3;fontColor=#123456;">
              <mxGeometry width="150" height="100"/></mxCell>
            </root></mxGraphModel>
            """).Pages[0].Render(new DrawioRenderOptions { LossPolicy = OfficeLossPolicy.Fail });
        var conversion = result.Topology.ToInterchangeEnvelope().ToVisio(
            new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve });
        var reopened = VisioDocument.Load(new MemoryStream(conversion.Document.ToBytes()));
        var shape = Assert.Single(Assert.Single(reopened.Pages).Shapes, item => item.Text == "Data");
        Assert.Equal(12, shape.TextStyle!.Size!.Value, 5);
        Assert.True(shape.TextStyle.Bold);
        Assert.True(shape.TextStyle.Italic);
        Assert.Equal(OfficeColor.FromRgb(18, 52, 86), shape.TextStyle.Color);
        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(reopened.ToBytes()));
        using var stream = package.GetEntry("visio/pages/page1.xml")!.Open();
        var curves = System.Xml.Linq.XDocument.Load(stream).Descendants().Where(e => (string?)e.Attribute("T") == "RelCubBezTo");
        Assert.Equal(3, curves.Count());
    }

    [Fact]
    public void BranchKeepsItsInvisibleAnchorAndIndependentCaptionsAfterSave() {
        var options = new DrawioRenderOptions { LossPolicy = OfficeLossPolicy.Fail };
        options.StencilLibraries.Add(DrawioStencilLibrary.Parse("""
            <shapes name="local">
              <shape name="Station"><foreground><include-shape name="mxgraph.flowchart.decision" x="0" y="0" w="100" h="100"/></foreground></shape>
            </shapes>
            """));
        var result = DrawioDocument.Parse("""
            <mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
            <mxCell id="station" vertex="1" parent="1" style="shape=local.station;" value="Station">
              <mxGeometry x="100" y="200" width="100" height="80"/></mxCell>
            <mxCell id="branch" edge="1" parent="1" source="station" target="bus" style="exitX=0.5;exitY=0;exitPerimeter=0;edgeStyle=orthogonalEdgeStyle;"><mxGeometry relative="1"/></mxCell>
            <mxCell id="bus" edge="1" parent="1" value="Bus"><mxGeometry relative="1">
              <mxPoint x="40" y="60" as="sourcePoint"/><mxPoint x="440" y="60" as="targetPoint"/></mxGeometry></mxCell>
            <mxCell id="a" vertex="1" parent="bus" style="edgeLabel;align=left;verticalAlign=top;" value="One"><mxGeometry relative="1" x="-0.7" y="24"/></mxCell>
            <mxCell id="b" vertex="1" parent="bus" style="edgeLabel;" value="Two"><mxGeometry relative="1" x="-0.4" y="-24"/></mxCell>
            <mxCell id="c" vertex="1" parent="bus" style="edgeLabel;" value="Three"><mxGeometry relative="1" x="0.6"><mxPoint as="offset" y="28"/></mxGeometry></mxCell>
            </root></mxGraphModel>
            """).Pages[0].Render(options);
        var conversion = result.Topology.ToInterchangeEnvelope().ToVisio(
            new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve });
        var reopened = VisioDocument.Load(new MemoryStream(conversion.Document.ToBytes()));
        var page = Assert.Single(reopened.Pages);
        Assert.Equal(2, page.Connectors.Count);
        foreach (var name in new[] { "One", "Two", "Three", "Station" }) Assert.Contains(page.Shapes, item => item.Text == name);
        var first = page.Shapes.Single(item => item.Text == "One");
        Assert.Equal(OfficeAlignment.Left, first.TextStyle?.HorizontalAlignment);
        Assert.Equal(OfficeTextVerticalAlignment.Top, first.TextStyle?.VerticalAlignment);
        var branch = page.Connectors.Single(x => x.Id == "branch");
        Assert.Equal("Station", branch.From!.Text);
        Assert.Equal(0, branch.To!.LinePattern);
        Assert.Equal(0, branch.To.FillPattern);
        Assert.Contains("One", result.ToEditableSvg());
        Assert.NotEmpty(result.ToEditablePng());
    }
}
