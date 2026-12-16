using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;
using global::ChartForgeX.Primitives;
using global::ChartForgeX.Topology;
using OfficeIMO.Visio;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Tests;

public sealed partial class OfficeVisioVisualIntegrationTests {
    [Fact]
    public void ConnectorWithoutPreparedBoundsResizesForTheSelectedFont() {
        var envelope = PlacementEnvelope();
        var edge = envelope.Edges[0];
        edge.Label = "Large\nLabel";
        var options = new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve };
        double Height() {
            var result = envelope.ToOfficeVisio(options);
            var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
            var bounds = Assert.Single(page.Connectors).GetLabelBounds();
            return bounds.Top.ToInches() - bounds.Bottom.ToInches();
        }
        var original = Height();
        edge.Topology!.TextStyle = new global::ChartForgeX.Typography.TextStyleOverride { FontSize = 32 };
        Assert.True(Height() > original);
    }

    [Fact]
    public void NodeAndConnectorCaptionsKeepSeparateFontOverridesAfterSave() {
        var envelope = PlacementEnvelope();
        var caption = envelope.Nodes[0];
        caption.Extensions["mermaid.captionAlignment"] = "right";
        caption.LabelColor = "#002244";
        caption.Topology!.TextStyle = new global::ChartForgeX.Typography.TextStyleOverride {
            FontFamily = "Arial, sans-serif", FontSize = 20, FontWeight = 700, Italic = true,
            Color = ChartColor.FromHex("#663399")
        };
        var edge = envelope.Edges[0];
        edge.Label = "Read";
        edge.Topology!.TextStyle = new global::ChartForgeX.Typography.TextStyleOverride {
            FontSize = 15, FontWeight = 400,
            UnderlineStyle = global::ChartForgeX.Typography.TextDecorationStyle.Double,
            StrikethroughStyle = global::ChartForgeX.Typography.TextDecorationStyle.Double
        };
        var result = envelope.ToOfficeVisio(new OfficeVisioVisualOptions {
            LayoutMode = OfficeVisioVisualLayoutMode.Preserve, PixelsPerInch = 120
        });
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
        var node = Assert.Single(page.Shapes, item => item.Id == "api").TextStyle!;
        Assert.Equal(OfficeAlignment.Right, node.HorizontalAlignment);
        Assert.Equal(OfficeColor.FromRgb(102, 51, 153), node.Color);
        Assert.Equal("Arial", node.FontFamily);
        Assert.Equal(12, node.FontSize!.Value.ToPoints(), 5);
        Assert.True(node.Bold);
        Assert.True(node.Italic);
        var link = Assert.Single(page.Connectors).TextStyle!;
        Assert.Equal(9, link.FontSize!.Value.ToPoints(), 5);
        Assert.Equal(OfficeIMO.OfficeTextDecorationStyle.Double, link.UnderlineStyle);
        Assert.Equal(OfficeIMO.OfficeTextDecorationStyle.Double, link.StrikethroughStyle);
        Assert.False(link.Bold == true);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CaptionPlacementAndConnectorPaintSurviveEditableExport(bool textOverride) {
        var envelope = PlacementEnvelope();
        var caption = envelope.Nodes[0];
        caption.Topology!.Shape = TopologyNodeShape.TextBlock;
        caption.Extensions["drawio.align"] = "right";
        caption.Extensions["drawio.verticalAlign"] = "bottom";
        var edge = envelope.Edges[0];
        edge.Label = "Read";
        edge.LabelColor = "#123456";
        edge.Topology!.StrokeWidth = 4;
        if (textOverride) edge.Topology.TextStyle = new global::ChartForgeX.Typography.TextStyleOverride {
            Color = ChartColor.FromHex("#cc0033")
        };
        var result = envelope.ToOfficeVisio(new OfficeVisioVisualOptions {
            LayoutMode = OfficeVisioVisualLayoutMode.Preserve, PixelsPerInch = 120
        });
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
        var text = Assert.Single(page.Shapes, item => item.Id == "api").TextStyle;
        Assert.Equal(OfficeAlignment.Right, text?.HorizontalAlignment);
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, text?.VerticalAlignment);
        var connector = Assert.Single(page.Connectors);
        Assert.Equal(4d / 120, connector.StrokeWidth.ToInches(), 6);
        Assert.Equal(textOverride ? OfficeColor.FromRgb(204, 0, 51) : OfficeColor.FromRgb(18, 52, 86), connector.TextStyle?.Color);
    }

    [Fact]
    public void TransparentConnectionPointStaysGluedWithoutVisibleInk() {
        var envelope = PlacementEnvelope();
        var anchor = envelope.Nodes[0];
        anchor.Id = " api ";
        envelope.Edges[0].SourceId = anchor.Id;
        anchor.Label = string.Empty;
        anchor.Subtitle = null;
        anchor.Topology!.Shape = TopologyNodeShape.Rectangle;
        anchor.Topology.Opacity = 0;
        anchor.Topology.ShowLabel = false;

        var result = envelope.ToOfficeVisio(new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve });
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
        var point = Assert.Single(page.Shapes, item => item.Id == "api");
        Assert.Same(point, Assert.Single(page.Connectors).StartShape);
        Assert.True(string.IsNullOrEmpty(point.Text));
        Assert.Equal(0, point.FillPattern);
        Assert.Equal(0, point.NativeLinePattern);
    }

    [Fact]
    public void InvisibleLayoutLinkRetainsGlueWithoutAddingAVisibleRelationship() {
        var envelope = PlacementEnvelope();
        envelope.Edges[0].Topology!.Opacity = 0;
        var result = envelope.ToOfficeVisio(new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve });
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
        var link = Assert.Single(page.Connectors);
        Assert.Equal("api", link.StartShape!.Id);
        Assert.Equal("database", link.EndShape!.Id);
        Assert.Equal(0, link.NativeLinePattern);
        Assert.True(string.IsNullOrEmpty(link.Label));
    }

    [Fact]
    public void AuthoredEllipseAndDiamondRemainNativeAfterSaving() {
        var envelope = PlacementEnvelope();
        envelope.Nodes[0].Topology!.Shape = TopologyNodeShape.Ellipse;
        envelope.Nodes[1].Topology!.Shape = TopologyNodeShape.Diamond;
        var options = new OfficeVisioVisualOptions { PixelsPerInch = 100, LayoutMode = OfficeVisioVisualLayoutMode.Preserve };
        var result = envelope.ToOfficeVisio(options);
        Assert.DoesNotContain(result.Report.NativeDiagnostics, item => item.Code == OfficeVisioVisualDiagnosticCode.NodeShapeNormalized);

        byte[] bytes = result.Document.ToBytes();
        var copy = VisioDocument.Load(new MemoryStream(bytes));
        var page = Assert.Single(copy.Pages);
        Assert.Contains(page.Shapes, shape => shape.Id == "api" && shape.MasterNameU == "Ellipse" && shape.Text == "API");
        Assert.Contains(page.Shapes, shape => shape.Id == "database" && shape.MasterNameU == "Diamond");
        Assert.Equal("api", Assert.Single(page.Connectors).StartShape!.Id);
        Assert.Equal("database", Assert.Single(page.Connectors).EndShape!.Id);

        using var package = Package.Open(new MemoryStream(bytes), FileMode.Open, FileAccess.Read);
        using var part = package.GetPart(new Uri("/visio/pages/page1.xml", UriKind.Relative)).GetStream();
        var pageXml = XDocument.Load(part);
        XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";

        (double X, double Y)[] Outline(string shapeName) {
            var shape = Assert.Single(pageXml.Root!.Element(ns + "Shapes")!.Elements(ns + "Shape"),
                element => (string?)element.Attribute("NameU") == shapeName);
            var geometry = Assert.Single(shape.Elements(ns + "Section"), element => (string?)element.Attribute("N") == "Geometry");
            return geometry.Elements(ns + "Row").Where(row => (string?)row.Attribute("T") is "MoveTo" or "LineTo")
                .Select(row => (Cell(row, "X"), Cell(row, "Y"))).ToArray();
        }

        double Cell(XElement row, string name) =>
            XmlConvert.ToDouble(Assert.Single(row.Elements(ns + "Cell"), cell => (string?)cell.Attribute("N") == name).Attribute("V")!.Value);

        // The ellipse is a native Ellipse row inscribed in the shape: centre, then a point on each axis.
        var ellipseShape = Assert.Single(pageXml.Root!.Element(ns + "Shapes")!.Elements(ns + "Shape"),
            element => (string?)element.Attribute("NameU") == "Ellipse");
        var ellipse = Assert.Single(Assert.Single(ellipseShape.Elements(ns + "Section"), element => (string?)element.Attribute("N") == "Geometry")
            .Elements(ns + "Row"), row => (string?)row.Attribute("T") == "Ellipse");
        Assert.True(Cell(ellipse, "X") > 0D && Cell(ellipse, "Y") > 0D);
        Assert.Equal(2D * Cell(ellipse, "X"), Cell(ellipse, "A"), 6);
        Assert.Equal(Cell(ellipse, "Y"), Cell(ellipse, "B"), 6);
        Assert.Equal(Cell(ellipse, "X"), Cell(ellipse, "C"), 6);
        Assert.Equal(2D * Cell(ellipse, "Y"), Cell(ellipse, "D"), 6);
        var diamond = Outline("Diamond");
        Assert.Contains((1D, 0D), diamond);
        Assert.Contains((2D, .5D), diamond);
        Assert.Contains((1D, 1D), diamond);
        Assert.Contains((0D, .5D), diamond);
        Assert.DoesNotContain((0D, 0D), diamond);
    }

    [Theory]
    [InlineData(0, 1, "")]
    [InlineData(1, 0, "API")]
    [InlineData(1, 1, "API")]
    public void InvisibleSurfacePaintStaysHiddenAfterReopen(double opacity, double surface, string text) {
        var envelope = PlacementEnvelope();
        var topology = envelope.Nodes[0].Topology!;
        topology.Opacity = opacity;
        topology.SurfaceOpacity = surface;
        topology.SurfacePaths.Add(new TopologyPathDecoration("outline", "M 10 5 L 20 30 L 100 80",
            fill: opacity * surface == 0 ? ChartColor.Black : ChartColor.Transparent, stroke: ChartColor.Transparent, strokeWidth: 1));
        var result = envelope.ToOfficeVisio(new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve });
        var page = Assert.Single(VisioDocument.Load(new MemoryStream(result.Document.ToBytes())).Pages);
        var shape = Assert.Single(page.Shapes, item => item.Id == "api");
        Assert.Equal(0, shape.FillPattern);
        Assert.Equal(0, shape.NativeLinePattern);
        Assert.Equal(text, shape.Text ?? string.Empty);
        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(result.Document.ToBytes()));
        using var stream = package.GetEntry("visio/pages/page1.xml")!.Open();
        var rows = XDocument.Load(stream).Descendants().Where(e => (string?)e.Attribute("T") == "RelMoveTo");
        Assert.Contains(rows, row => row.Elements().Any(cell => (string?)cell.Attribute("N") == "X" && (string?)cell.Attribute("V") == "0.05"));
    }

    [Fact]
    public void CustomNodeSurfaceKeepsEditableContourAndGlue() {
        var envelope = PlacementEnvelope();
        envelope.Nodes[0].Topology!.SurfacePaths.Add(new TopologyPathDecoration(
            "custom-contour", "M 20 80 L 100 10 L 180 80", fill: ChartColor.Black, close: true));
        var options = new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve };

        var result = envelope.ToOfficeVisio(options);
        Assert.True(result.Report.AllProjectedObjectsEditable);
        Assert.DoesNotContain(result.Report.NativeDiagnostics, item => item.Feature == "nodeSurfacePaths");
        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(result.Document.ToBytes()));
        using var stream = package.GetEntry("visio/pages/page1.xml")!.Open();
        var rows = System.Xml.Linq.XDocument.Load(stream).Descendants().Where(e => (string?)e.Attribute("T") == "RelLineTo");
        Assert.Contains(rows, row => row.Elements().Any(cell => (string?)cell.Attribute("N") == "X" && (string?)cell.Attribute("V") == "0.5"));

        var reopened = VisioDocument.Load(new MemoryStream(result.Document.ToBytes()));
        var page = Assert.Single(reopened.Pages);
        Assert.Contains(page.Shapes, shape => shape.Id == "api" && shape.MasterNameU == "Process" && shape.Text == "API");
        Assert.Equal("api", Assert.Single(page.Connectors).StartShape!.Id);
    }

    [Theory]
    [InlineData(TopologyNodeShape.Stadium, null)]
    [InlineData(TopologyNodeShape.Circle, null)]
    [InlineData(TopologyNodeShape.Rectangle, 12D)]
    [InlineData(null, 12D)]
    public void UnrepresentableContourReportsLossAndCanBeRejected(TopologyNodeShape? shape, double? cornerRadius) {
        var envelope = PlacementEnvelope();
        envelope.Nodes[0].Topology!.Shape = shape;
        envelope.Nodes[0].Topology!.CornerRadius = cornerRadius;
        var options = new OfficeVisioVisualOptions { LayoutMode = OfficeVisioVisualLayoutMode.Preserve };

        var result = envelope.ToOfficeVisio(options);
        Assert.True(result.Report.AllProjectedObjectsEditable);
        Assert.True(result.Report.HasLoss);
        var diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == OfficeVisioVisualDiagnosticCode.NodeShapeNormalized);
        Assert.Equal("api", diagnostic.EntityId);
        Assert.Equal("nodeShape", diagnostic.Feature);
        Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);

        options.RejectedDiagnostics.Add(OfficeVisioVisualDiagnosticCode.NodeShapeNormalized);
        var error = Assert.Throws<OfficeVisioVisualFidelityException>(() => envelope.ToOfficeVisio(options));
        Assert.Contains(error.Report.NativeDiagnostics, item => item.Code == OfficeVisioVisualDiagnosticCode.NodeShapeNormalized);
    }
}
