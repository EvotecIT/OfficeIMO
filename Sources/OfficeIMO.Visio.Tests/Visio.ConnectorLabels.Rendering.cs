using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class VisioConnectorLabelRenderingTests {
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private static readonly XNamespace Legacy = "http://schemas.microsoft.com/visio/2003/core";

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ShortCenteredLabelKeepsItsAnchorAfterNativeRoundTrip(bool package, bool resolveOverlaps) {
        VisioDocument document = CreateLabelDocument();
        AssertRenderedCenter(document.Pages[0], 2, 1.5, resolveOverlaps);

        VisioDocument reopened = package
            ? VisioDocument.Load(new MemoryStream(document.ToBytes()))
            : VisioLegacyRoutes.LoadXml(new MemoryStream(document.ToVdx().Value)).Value;

        VisioConnector connector = Assert.Single(reopened.Pages[0].Connectors);
        Assert.Equal(0.4, connector.LabelPlacement!.Width.ToInches(), 8);
        Assert.Equal(0.12, connector.LabelPlacement.Height.ToInches(), 8);
        Assert.Equal(2, connector.LabelPlacement.PinX!.Value.ToInches(), 8);
        Assert.Equal(1.5, connector.LabelPlacement.PinY!.Value.ToInches(), 8);
        AssertRenderedCenter(reopened.Pages[0], 2, 1.5, resolveOverlaps);
    }

    [Theory]
    [InlineData(0, false)]
    [InlineData(0, true)]
    [InlineData(90, false)]
    [InlineData(90, true)]
    public void NativeOffCenterTextPinRotatesWithinTheAuthoredLabelBox(double angleDegrees, bool resolveOverlaps) {
        XDocument native = XDocument.Load(new MemoryStream(CreateLabelDocument().ToVdx().Value));
        XElement textTransform = Assert.Single(native.Descendants(Legacy + "TextXForm"));
        textTransform.Element(Legacy + "TxtLocPinX")!.Value = "0.05";
        textTransform.Element(Legacy + "TxtLocPinY")!.Value = "0.01";
        textTransform.Element(Legacy + "TxtAngle")!.Value =
            (angleDegrees * Math.PI / 180).ToString("R", CultureInfo.InvariantCulture);
        using var stream = new MemoryStream();
        native.Save(stream);
        stream.Position = 0;
        VisioPage page = VisioLegacyRoutes.LoadXml(stream).Value.Pages[0];

        // The authored .4 x .12 box has a center .15 x .05 from its explicit local pin.
        // Renderer minimum fitting dimensions must not become part of that native transform.
        double centerX = angleDegrees == 0 ? 2.15 : 1.95;
        double centerY = angleDegrees == 0 ? 1.55 : 1.65;
        AssertRenderedCenter(page, centerX, centerY, resolveOverlaps);
    }

    [Fact]
    public void OverlapSearchCentersItsExpandedBoundsOnTheAuthoredLabelCenter() {
        VisioDocument document = CreateLabelDocument();
        VisioPage page = document.Pages[0];
        VisioConnector connector = Assert.Single(page.Connectors);
        connector.Label = "Review!";
        connector.PlaceLabel(0.5, width: OfficeLength.Inches(0.4), height: OfficeLength.Inches(0.12));
        VisioShape obstacle = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.73, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.08, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.1, page.DefaultUnit)), string.Empty);

        XDocument svg = XDocument.Parse(page.ToSvgText(new VisioImageExportOptions {
            Scale = 100D / 96D,
            ResolveConnectorLabelOverlaps = true
        }));
        XElement background = Assert.Single(svg.Descendants(Svg + "rect"),
            rect => (string?)rect.Attribute("data-officeimo-connector-label-background") == "true");

        Assert.Equal("true", (string?)background.Attribute("data-officeimo-label-adjusted"));
        double labelLeft = double.Parse(background.Attribute("x")!.Value, CultureInfo.InvariantCulture);
        Assert.True(labelLeft >= (obstacle.PinX.ToInches() + obstacle.Width.ToInches() / 2) * 100,
            "The adjusted label still intersects the obstacle.");
    }

    private static VisioDocument CreateLabelDocument() {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Short label").Size(OfficeLength.Inches(4), OfficeLength.Inches(3));
        VisioConnector connector = page.AddConnector("label", new OfficePoint(1, 1.5), new OfficePoint(3, 1.5));
        connector.LinePattern = 0;
        connector.Label = "X";
        connector.PlaceLabelAt(OfficeLength.Inches(2), OfficeLength.Inches(1.5), width: OfficeLength.Inches(0.4), height: OfficeLength.Inches(0.12));
        connector.TextStyle = new VisioTextStyle {
            FontSize = OfficeLength.Points(9),
            Color = OfficeColor.Black,
            BackgroundColor = OfficeColor.Red,
            HorizontalAlignment = OfficeAlignment.Center,
            VerticalAlignment = OfficeTextVerticalAlignment.Center
        };
        return document;
    }

    private static void AssertRenderedCenter(VisioPage page, double centerX, double centerY, bool resolveOverlaps) {
        const double pixelsPerInch = 100;
        double expectedX = centerX * pixelsPerInch;
        double expectedY = (page.Height.ToInches() - centerY) * pixelsPerInch;
        XDocument svg = XDocument.Parse(page.ToSvgText(new VisioImageExportOptions {
            Scale = pixelsPerInch / 96D,
            ResolveConnectorLabelOverlaps = resolveOverlaps
        }));
        XElement background = Assert.Single(svg.Descendants(Svg + "rect"),
            rect => (string?)rect.Attribute("data-officeimo-connector-label-background") == "true");
        double Read(string name) => double.Parse(background.Attribute(name)!.Value, CultureInfo.InvariantCulture);
        Assert.Equal(expectedX, Read("x") + Read("width") / 2, 3);
        Assert.Equal(expectedY, Read("y") + Read("height") / 2, 3);

        OfficeRasterImage raster = VisualBaselineTestSupport.DecodePng(page.ToImage(new VisioImageExportOptions {
            Scale = pixelsPerInch / 96D,
            Supersampling = 1,
            ResolveConnectorLabelOverlaps = resolveOverlaps
        }).Bytes, "Connector label PNG could not be decoded.");
        int left = raster.Width, top = raster.Height, right = -1, bottom = -1;
        for (int y = 0; y < raster.Height; y++) {
            for (int x = 0; x < raster.Width; x++) {
                OfficeColor color = raster.GetPixel(x, y);
                if (color.R > 200 && color.G < 30 && color.B < 30) {
                    left = Math.Min(left, x);
                    top = Math.Min(top, y);
                    right = Math.Max(right, x);
                    bottom = Math.Max(bottom, y);
                }
            }
        }
        Assert.True(right >= left && bottom >= top, "Connector label background was not rendered.");
        Assert.InRange((left + right) / 2D, expectedX - 1, expectedX + 1);
        Assert.InRange((top + bottom) / 2D, expectedY - 1, expectedY + 1);
    }
}
