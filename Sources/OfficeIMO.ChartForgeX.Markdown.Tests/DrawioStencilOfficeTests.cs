using System.IO.Compression;
using System.Xml.Linq;
using global::ChartForgeX.Drawio;
using OfficeIMO.Visio;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Markdown.Tests;

public sealed class DrawioStencilOfficeTests {
    [Fact]
    public void StencilCurvesAndConnectorsSurviveAnEditableVisioRoundTrip() {
        var options = new DrawioRenderOptions();
        options.StencilLibraries.Add(DrawioStencilLibrary.Parse("""
            <shapes name="local">
              <shape name="Station"><foreground><ellipse x="0" y="0" w="100" h="100"/><fillstroke/></foreground></shape>
            </shapes>
            """));
        var result = DrawioDocument.Parse("""
            <mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
            <mxCell id="station" vertex="1" parent="1" style="shape=local.station;" value="Station">
              <mxGeometry x="40" y="40" width="100" height="80"/></mxCell>
            <mxCell id="terminal" vertex="1" parent="1"><mxGeometry x="270" y="60" width="60" height="40"/></mxCell>
            <mxCell id="link" edge="1" parent="1" source="station" target="terminal" style="exitX=1;exitY=0.5;exitPerimeter=0;">
              <mxGeometry relative="1"/></mxCell>
            </root></mxGraphModel>
            """).Pages[0].Render(options);
        var conversion = result.Topology.ToInterchangeEnvelope().ToOfficeVisio(
            new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve });
        var reopened = VisioDocument.Load(new MemoryStream(conversion.Document.ToBytes()));
        var page = Assert.Single(reopened.Pages);
        var station = Assert.Single(page.Shapes, item => item.Text == "Station");
        Assert.Same(station, Assert.Single(page.Connectors).StartShape);
        using var package = new ZipArchive(new MemoryStream(reopened.ToBytes()));
        using var stream = package.GetEntry("visio/pages/page1.xml")!.Open();
        var rows = XDocument.Load(stream).Descendants().Where(e => (string?)e.Attribute("T") == "RelCubBezTo");
        Assert.Equal(4, rows.Count());
    }
}
