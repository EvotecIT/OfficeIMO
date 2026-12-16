using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class VisioLayerRenderingTests {
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private const double PixelsPerInch = 40;

    [Fact]
    public void DefaultPreviewUsesScreenLayersAcrossRetainedAndCanonicalApis() {
        VisioDocument document = CreateLayerDocument();
        VisioPage page = document.Pages[0];

        AssertLayerShapes(XDocument.Parse(page.ToSvgText()), VisioLayerRenderMode.Visible);
        AssertLayerShapes(XDocument.Parse(document.ToSvgText()), VisioLayerRenderMode.Visible);
        AssertLayerShapes(ReadSvg(page.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg })), VisioLayerRenderMode.Visible);
        AssertLayerPixels(Decode(page.ToImage().Bytes), 96, VisioLayerRenderMode.Visible);
        AssertLayerPixels(Decode(document.ToImage().Bytes), 96, VisioLayerRenderMode.Visible);
        AssertLayerPixels(Decode(page.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Png }).Bytes), 96, VisioLayerRenderMode.Visible);
    }

    [Theory]
    [InlineData(VisioLayerRenderMode.Visible)]
    [InlineData(VisioLayerRenderMode.Printable)]
    [InlineData(VisioLayerRenderMode.All)]
    public void LayerModesKeepIndependentFlagsAndMixedMembershipAfterNativeReload(VisioLayerRenderMode mode) {
        foreach (VisioDocument document in NativeVersions(CreateLayerDocument())) {
            VisioPage page = document.Pages[0];
            byte[] nativeBefore = document.ToVdx().Value;
            string svg = page.ToSvgText(new VisioImageExportOptions { LayerMode = mode });
            AssertLayerShapes(XDocument.Parse(svg), mode);
            Assert.Equal(mode == VisioLayerRenderMode.All, svg.Contains("Disabled text"));
            Assert.Equal(mode != VisioLayerRenderMode.Printable, svg.Contains("Screen text"));
            Assert.Equal(mode != VisioLayerRenderMode.Visible, svg.Contains("Print text"));
            Assert.Contains("Mixed text", svg);
            Assert.Contains("Unassigned text", svg);

            byte[] png = page.ToImage(new VisioImageExportOptions {
                LayerMode = mode, Scale = PixelsPerInch / 96D, Supersampling = 1,
                Content = VisioImageContent.All & ~VisioImageContent.ShapeText
            }).Bytes;
            AssertLayerPixels(Decode(png), PixelsPerInch, mode);
            OfficeImageExportResult canonical = document.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Png,
                LayerMode = mode, Scale = PixelsPerInch / 96D, Supersampling = 1,
                Content = VisioImageContent.All & ~VisioImageContent.ShapeText
            });
            AssertLayerPixels(Decode(canonical.Bytes), PixelsPerInch, mode);

            Assert.Equal(nativeBefore, document.ToVdx().Value);
            Assert.Equal(5, page.Shapes.Count);
            Assert.False(page.FindLayer("Disabled")!.Visible);
            Assert.False(page.FindLayer("Disabled")!.Print);
            Assert.Equal(2, page.Shapes.Single(shape => shape.NameU == "Mixed").LayerNames.Count);
        }
    }

    [Fact]
    public void DisplayAndUniversalNamesUseCaseInsensitiveFirstMatchAndUnknownMembershipRemainsVisible() {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Aliases").Size(OfficeLength.Inches(4), OfficeLength.Inches(2));
        page.LayerList.Add(new VisioLayer("Translated name", "Shared") { Visible = false, Print = false });
        page.LayerList.Add(new VisioLayer("Shared", "Other") { Visible = true, Print = true });
        VisioShape first = AddColoredShape(page, "First match", 0.7, OfficeColor.Red);
        first.LayerNames.Add("sHaReD");
        VisioShape second = AddColoredShape(page, "Universal", 2, OfficeColor.Blue);
        second.LayerNames.Add("oThEr");
        VisioShape unknown = AddColoredShape(page, "Unknown", 3.3, OfficeColor.Green);
        unknown.LayerNames.Add("Translated name");
        unknown.LayerNames.Add("Undeclared layer");

        foreach (VisioLayerRenderMode mode in new[] { VisioLayerRenderMode.Visible, VisioLayerRenderMode.Printable }) {
            XDocument svg = XDocument.Parse(page.ToSvgText(new VisioImageExportOptions { LayerMode = mode }));
            AssertShape(svg, "First match", false);
            AssertShape(svg, "Universal", true);
            AssertShape(svg, "Unknown", true);
            OfficeRasterImage raster = Decode(page.ToImage(new VisioImageExportOptions {
                LayerMode = mode, Scale = PixelsPerInch / 96D, Supersampling = 1,
                Content = VisioImageContent.All & ~VisioImageContent.ShapeText
            }).Bytes);
            AssertPixel(raster, PixelsPerInch, page.Height.ToInches(), 0.7, 1.3, OfficeColor.White);
            AssertPixel(raster, PixelsPerInch, page.Height.ToInches(), 2, 1.3, OfficeColor.Blue);
            AssertPixel(raster, PixelsPerInch, page.Height.ToInches(), 3.3, 1.3, OfficeColor.Green);
        }
    }

    [Fact]
    public void HiddenGroupKeepsVisibleAndUnassignedChildrenWithTheirNativeTransformsAndDiagnostics() {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Independent children").Size(OfficeLength.Inches(4), OfficeLength.Inches(2));
        page.AddLayer("Hidden").Visible = false;
        var group = new VisioShape("1", OfficeLength.Inches(2), OfficeLength.Inches(1), OfficeLength.Inches(4), OfficeLength.Inches(2), "Hidden parent") {
            Type = "Group", NameU = "Parent", FillColor = OfficeColor.Red, LinePattern = 0,
            TextStyle = new VisioTextStyle { FontFamily = "OfficeIMO Missing Hidden Parent Font" }
        };
        var visible = new VisioShape("2", OfficeLength.Inches(0.7), OfficeLength.Inches(1), OfficeLength.Inches(0.8), OfficeLength.Inches(0.8), "Visible child") {
            NameU = "Visible child", FillColor = OfficeColor.Blue, LinePattern = 0,
            TextStyle = new VisioTextStyle { FontFamily = "OfficeIMO Missing Visible Child Font" }
        };
        var unassigned = new VisioShape("3", OfficeLength.Inches(2), OfficeLength.Inches(1), OfficeLength.Inches(0.8), OfficeLength.Inches(0.8), "Unassigned child") {
            NameU = "Unassigned child", FillColor = OfficeColor.Green, LinePattern = 0
        };
        var hidden = new VisioShape("4", OfficeLength.Inches(3.3), OfficeLength.Inches(1), OfficeLength.Inches(0.8), OfficeLength.Inches(0.8), "Hidden child") {
            NameU = "Hidden child", FillColor = OfficeColor.Red, LinePattern = 0
        };
        group.ChildList.Add(visible); group.ChildList.Add(unassigned); group.ChildList.Add(hidden);
        page.ShapeList.Add(group);
        page.AddToLayer("Hidden", group).AddToLayer("Hidden", hidden);
        page.AddToLayer("Shown", visible);

        foreach (VisioDocument candidate in NativeVersions(document)) {
            VisioPage current = candidate.Pages[0];
            OfficeImageExportResult result = current.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg });
            XDocument svg = ReadSvg(result);
            AssertShape(svg, "Parent", false);
            AssertShape(svg, "Visible child", true);
            AssertShape(svg, "Unassigned child", true);
            AssertShape(svg, "Hidden child", false);
            Assert.DoesNotContain("Hidden parent", Encoding.UTF8.GetString(result.Bytes));
            Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Message.Contains("OfficeIMO Missing Hidden Parent Font"));
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("OfficeIMO Missing Visible Child Font"));
            OfficeRasterImage raster = Decode(current.ToImage(new VisioImageExportOptions {
                Scale = PixelsPerInch / 96D, Supersampling = 1,
                Content = VisioImageContent.All & ~VisioImageContent.ShapeText
            }).Bytes);
            AssertPixel(raster, PixelsPerInch, current.Height.ToInches(), 0.7, 1.3, OfficeColor.Blue);
            AssertPixel(raster, PixelsPerInch, current.Height.ToInches(), 2, 1.3, OfficeColor.Green);
            AssertPixel(raster, PixelsPerInch, current.Height.ToInches(), 3.3, 1.3, OfficeColor.White);
            AssertPixel(raster, PixelsPerInch, current.Height.ToInches(), 0.1, 0.1, OfficeColor.White);
        }
    }

    [Theory]
    [InlineData(VisioLayerRenderMode.Visible)]
    [InlineData(VisioLayerRenderMode.Printable)]
    [InlineData(VisioLayerRenderMode.All)]
    public void ConnectorLineAndLabelUseOwnMembershipIndependentlyOfHiddenEndpoints(VisioLayerRenderMode mode) {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Independent connectors").Size(OfficeLength.Inches(5), OfficeLength.Inches(3));
        page.AddLayer("Disabled").Visible = false;
        page.FindLayer("Disabled")!.Print = false;
        page.AddLayer("Screen").Print = false;
        VisioShape first = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), string.Empty);
        VisioShape second = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), string.Empty);
        first.FillColor = second.FillColor = OfficeColor.Green;
        first.LinePattern = second.LinePattern = 0;
        page.AddToLayer("Disabled", first).AddToLayer("Disabled", second);
        VisioConnector screen = page.AddConnector(first, second, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);
        screen.Label = "ScreenLink";
        screen.LineColor = OfficeColor.Red; screen.LineWeight = 0.08;
        screen.EndArrow = screen.StartArrow = OfficeLineMarkerKind.None;
        page.AddToLayer("Screen", screen);
        VisioConnector hidden = page.AddConnector("hidden", new OfficePoint(1, 0.8), new OfficePoint(4, 0.8));
        hidden.Label = "HiddenLink"; hidden.LineColor = OfficeColor.Blue; hidden.LineWeight = 0.08;
        hidden.EndArrow = hidden.StartArrow = OfficeLineMarkerKind.None;
        page.AddToLayer("Disabled", hidden);

        foreach (VisioDocument candidate in NativeVersions(document)) {
            VisioPage current = candidate.Pages[0];
            string svg = current.ToSvgText(new VisioImageExportOptions { LayerMode = mode });
            Assert.Equal(mode != VisioLayerRenderMode.Printable, svg.Contains("ScreenLink"));
            Assert.Equal(mode == VisioLayerRenderMode.All, svg.Contains("HiddenLink"));
            OfficeRasterImage raster = Decode(current.ToImage(new VisioImageExportOptions {
                LayerMode = mode, Scale = PixelsPerInch / 96D, Supersampling = 1,
                Content = VisioImageContent.All & ~(VisioImageContent.ShapeText | VisioImageContent.ConnectorLabels)
            }).Bytes);
            AssertPixel(raster, PixelsPerInch, current.Height.ToInches(), 2.5, 2.5,
                mode == VisioLayerRenderMode.Printable ? OfficeColor.White : OfficeColor.Red);
            AssertPixel(raster, PixelsPerInch, current.Height.ToInches(), 2.5, 0.8,
                mode == VisioLayerRenderMode.All ? OfficeColor.Blue : OfficeColor.White);
            AssertPixel(raster, PixelsPerInch, current.Height.ToInches(), 1, 2.7,
                mode == VisioLayerRenderMode.All ? OfficeColor.Green : OfficeColor.White);
            Assert.Equal(2, current.Shapes.Count);
            Assert.Equal(2, current.Connectors.Count);
        }
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Svg)]
    [InlineData(OfficeImageExportFormat.Png)]
    public void HiddenTextAndForeignContentDoNotTriggerExportLossPolicies(OfficeImageExportFormat format) {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Hidden diagnostics").Size(OfficeLength.Inches(3), OfficeLength.Inches(2));
        page.AddLayer("Disabled").Visible = false;
        page.FindLayer("Disabled")!.Print = false;
        VisioShape text = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), "Hidden text");
        text.TextStyle = new VisioTextStyle { FontFamily = "OfficeIMO Missing Hidden Shape Font" };
        VisioShape foreign = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), string.Empty);
        foreign.Type = "Foreign";
        VisioConnector connector = page.AddConnector("label", new OfficePoint(0.5, 0.2), new OfficePoint(2.5, 0.2));
        connector.Label = "Hidden label";
        connector.TextStyle = new VisioTextStyle { FontFamily = "OfficeIMO Missing Hidden Connector Font" };
        page.AddToLayer("Disabled", text).AddToLayer("Disabled", foreign).AddToLayer("Disabled", connector);
        var options = new VisioImageExportOptions {
            Supersampling = 1, LossPolicy = OfficeLossPolicy.Fail
        };

        foreach (VisioLayerRenderMode mode in new[] { VisioLayerRenderMode.Visible, VisioLayerRenderMode.Printable }) {
            options.LayerMode = mode;
            OfficeImageExportResult result = page.ToImage(options.WithFormat(format));
            Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.FontSubstituted);
            Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        }
        options.LayerMode = VisioLayerRenderMode.All;
        OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => page.ToImage(options.WithFormat(format)));
        Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Message.Contains("OfficeIMO Missing Hidden Shape Font"));
        Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Message.Contains("OfficeIMO Missing Hidden Connector Font"));
    }

    [Theory]
    [InlineData("shape")]
    [InlineData("line")]
    [InlineData("label")]
    public void HiddenObstaclesDoNotDisplaceVisibleConnectorLabels(string obstacleKind) {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Label visibility").Size(OfficeLength.Inches(4), OfficeLength.Inches(3));
        page.AddLayer("Hidden").Visible = false;
        if (obstacleKind == "shape") {
            VisioShape obstacle = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.73, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.08, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.1, page.DefaultUnit)), string.Empty);
            page.AddToLayer("Hidden", obstacle);
        } else {
            VisioConnector obstacle = page.AddConnector("obstacle", new OfficePoint(2, 1), new OfficePoint(2, 2));
            obstacle.LineWeight = 0.1;
            if (obstacleKind == "label") {
                obstacle.LinePattern = 0;
                obstacle.Label = "Hidden label";
                obstacle.PlaceLabelAt(OfficeLength.Inches(2), OfficeLength.Inches(1.5), width: OfficeLength.Inches(1.35), height: OfficeLength.Inches(0.34));
            }
            page.AddToLayer("Hidden", obstacle);
        }
        VisioConnector connector = page.AddConnector("visible", new OfficePoint(1, 1.5), new OfficePoint(3, 1.5));
        connector.LinePattern = 0; connector.Label = "X";
        connector.PlaceLabel(0.5, width: OfficeLength.Inches(0.4), height: OfficeLength.Inches(0.12));
        connector.TextStyle = new VisioTextStyle { BackgroundColor = OfficeColor.Red, Color = OfficeColor.Transparent };

        XDocument visibleSvg = XDocument.Parse(page.ToSvgText(new VisioImageExportOptions { Scale = 100D / 96D }));
        XElement visibleLabel = LabelBackground(visibleSvg, connector.Id);
        Assert.NotEqual("true", (string?)visibleLabel.Attribute("data-officeimo-label-adjusted"));
        Assert.Equal(200, ReadNumber(visibleLabel, "x") + ReadNumber(visibleLabel, "width") / 2, 3);
        Assert.Equal(150, ReadNumber(visibleLabel, "y") + ReadNumber(visibleLabel, "height") / 2, 3);
        OfficeRasterImage raster = Decode(page.ToImage(new VisioImageExportOptions { Scale = 100D / 96D, Supersampling = 1 }).Bytes);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(200, 150));

        XDocument allSvg = XDocument.Parse(page.ToSvgText(new VisioImageExportOptions { LayerMode = VisioLayerRenderMode.All, Scale = 100D / 96D }));
        Assert.Equal("true", (string?)LabelBackground(allSvg, connector.Id).Attribute("data-officeimo-label-adjusted"));
    }

    [Fact]
    public void ImageExportsAndOptionsSnapshotsPreserveLayerSelection() {
        VisioDocument document = CreateLayerDocument();
        VisioPage page = document.Pages[0];
        var options = new VisioImageExportOptions { LayerMode = VisioLayerRenderMode.All, Content = VisioImageContent.All & ~VisioImageContent.ShapeText };
        VisioImageExportOptions snapshot = options.Clone();
        options.LayerMode = VisioLayerRenderMode.Visible;
        AssertLayerShapes(ReadSvg(page.ToImage(snapshot.WithFormat(OfficeImageExportFormat.Svg))), VisioLayerRenderMode.All);
        var imageOptions1 = new VisioImageExportOptions();
        imageOptions1.LayerMode = VisioLayerRenderMode.Printable;
        imageOptions1.Format = OfficeImageExportFormat.Svg;
        AssertLayerShapes(ReadSvg(page.ToImage(imageOptions1.WithFormat(OfficeImageExportFormat.Svg))), VisioLayerRenderMode.Printable);
        var imageOptions2 = new VisioImageExportOptions();
        imageOptions2.LayerMode = VisioLayerRenderMode.All;
        imageOptions2.Format = OfficeImageExportFormat.Svg;
        AssertLayerShapes(ReadSvg(document.ToImage(imageOptions2.WithFormat(OfficeImageExportFormat.Svg))), VisioLayerRenderMode.All);
        var imageOptions3 = new VisioImageExportOptions();
        imageOptions3.LayerMode = VisioLayerRenderMode.Printable;
        imageOptions3.Format = OfficeImageExportFormat.Svg;
        OfficeImageExportResult batchPage = Assert.Single(document.ToImages(imageOptions3.WithFormat(OfficeImageExportFormat.Svg)));
        AssertLayerShapes(ReadSvg(batchPage), VisioLayerRenderMode.Printable);
    }

    [Fact]
    public void InvalidLayerSelectionIsRejectedByEveryExportSurface() {
        VisioPage page = VisioDocument.Create().AddPage("Invalid");
        const VisioLayerRenderMode invalid = (VisioLayerRenderMode)99;
        Assert.Throws<ArgumentOutOfRangeException>(() => page.ToSvgText(new VisioImageExportOptions { LayerMode = invalid }));
        Assert.Throws<ArgumentOutOfRangeException>(() => page.ToImage(new VisioImageExportOptions { LayerMode = invalid }).Bytes);
        Assert.Throws<ArgumentOutOfRangeException>(() => page.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg, LayerMode = invalid }));
        Assert.Throws<ArgumentOutOfRangeException>(() => page.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Png, LayerMode = invalid }));
    }

    private static VisioDocument CreateLayerDocument() {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Layer flags").Size(OfficeLength.Inches(6), OfficeLength.Inches(2));
        page.AddLayer("Disabled").Visible = false;
        page.FindLayer("Disabled")!.Print = false;
        page.AddLayer("Screen").Print = false;
        page.AddLayer("Print").Visible = false;
        page.AddToLayer("Disabled", AddColoredShape(page, "Disabled", 0.6, OfficeColor.Red));
        page.AddToLayer("Screen", AddColoredShape(page, "Screen", 1.8, OfficeColor.Blue));
        page.AddToLayer("Print", AddColoredShape(page, "Print", 3, OfficeColor.Green));
        VisioShape mixed = AddColoredShape(page, "Mixed", 4.2, OfficeColor.FromRgb(255, 165, 0));
        page.AddToLayer("Screen", mixed).AddToLayer("Print", mixed);
        AddColoredShape(page, "Unassigned", 5.4, OfficeColor.FromRgb(128, 0, 128));
        return document;
    }

    private static VisioShape AddColoredShape(VisioPage page, string name, double pinX, OfficeColor color) {
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(pinX, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), name + " text");
        shape.NameU = name; shape.FillColor = color; shape.LinePattern = 0;
        shape.TextStyle = new VisioTextStyle { FontSize = OfficeLength.Points(5) };
        return shape;
    }

    private static IEnumerable<VisioDocument> NativeVersions(VisioDocument document) {
        yield return document;
        yield return VisioLegacyRoutes.LoadXml(new MemoryStream(document.ToVdx().Value)).Value;
        yield return VisioDocument.Load(new MemoryStream(document.ToBytes()));
    }

    private static void AssertLayerShapes(XDocument svg, VisioLayerRenderMode mode) {
        AssertShape(svg, "Disabled", mode == VisioLayerRenderMode.All);
        AssertShape(svg, "Screen", mode != VisioLayerRenderMode.Printable);
        AssertShape(svg, "Print", mode != VisioLayerRenderMode.Visible);
        AssertShape(svg, "Mixed", true);
        AssertShape(svg, "Unassigned", true);
    }

    private static void AssertShape(XDocument svg, string name, bool expected) =>
        Assert.Equal(expected, svg.Descendants(Svg + "g").Any(group => (string?)group.Attribute("data-visio-nameu") == name));

    private static void AssertLayerPixels(OfficeRasterImage image, double scale, VisioLayerRenderMode mode) {
        AssertPixel(image, scale, 2, 0.6, 1.3, mode == VisioLayerRenderMode.All ? OfficeColor.Red : OfficeColor.White);
        AssertPixel(image, scale, 2, 1.8, 1.3, mode == VisioLayerRenderMode.Printable ? OfficeColor.White : OfficeColor.Blue);
        AssertPixel(image, scale, 2, 3, 1.3, mode == VisioLayerRenderMode.Visible ? OfficeColor.White : OfficeColor.Green);
        AssertPixel(image, scale, 2, 4.2, 1.3, OfficeColor.FromRgb(255, 165, 0));
        AssertPixel(image, scale, 2, 5.4, 1.3, OfficeColor.FromRgb(128, 0, 128));
    }

    private static void AssertPixel(OfficeRasterImage image, double scale, double pageHeight, double x, double y, OfficeColor expected) =>
        Assert.Equal(expected, image.GetPixel((int)Math.Round(x * scale), (int)Math.Round((pageHeight - y) * scale)));

    private static XDocument ReadSvg(OfficeImageExportResult result) => XDocument.Parse(Encoding.UTF8.GetString(result.Bytes));

    private static OfficeRasterImage Decode(byte[] bytes) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(bytes, out OfficeRasterImage? image), "Rendered PNG must decode.");
        return image!;
    }

    private static XElement LabelBackground(XDocument svg, string connectorId) => Assert.Single(svg.Descendants(Svg + "g")
        .Single(group => (string?)group.Attribute("data-visio-connector-id") == connectorId)
        .Descendants(Svg + "rect"), rect => (string?)rect.Attribute("data-officeimo-connector-label-background") == "true");

    private static double ReadNumber(XElement element, string name) => double.Parse(element.Attribute(name)!.Value, CultureInfo.InvariantCulture);
}
