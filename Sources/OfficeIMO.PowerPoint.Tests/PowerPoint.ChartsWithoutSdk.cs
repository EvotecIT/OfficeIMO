using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointChartsWithoutSdkTests {
    [Fact]
    public void ChartEditsAreWrittenToTheSavedChartPart() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()));
        Edit(presentation.Slides[0].Charts.Single());
        using var package = PowerPointPackageFixture.Open(presentation.ToBytes());
        using Stream markup = package.PresentationPart!.SlideParts.Single().ChartParts.Single().GetStream();
        XElement space = XElement.Load(markup);
        XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement chart = space.Element(c + "chart")!;
        Assert.Equal("Revenueby quarter", string.Concat(chart.Element(c + "title")!.Descendants(a + "t")
            .Select(text => text.Value.Replace("\n", ""))));
        var legend = chart.Element(c + "legend")!;
        Assert.Equal("b", (string?)legend.Element(c + "legendPos")!.Attribute("val"));
        Assert.Contains((string?)legend.Element(c + "overlay")!.Attribute("val"), new[] { "1", "true" });
        var axis = chart.Descendants(c + "valAx").Single();
        Assert.Equal("Amount", axis.Element(c + "title")!.Descendants(a + "t").Single().Value);
        Assert.Equal("0.0", (string?)axis.Element(c + "numFmt")!.Attribute("formatCode"));
        Assert.Contains(chart.Descendants(c + "separator"), separator => separator.Value == "|");
    }

    private static void Edit(PowerPointChart chart) {
        chart.Title("Revenue\nby quarter")
            .TitleTextStyle(fontSize: OfficeLength.Points(18), bold: true, color: OfficeColor.Accent2)
            .SetLegend(OfficeChartLegendPosition.Bottom, overlay: true)
            .LegendTextStyle(italic: true, fontFamily: "Arial")
            .ValueAxisTitle("Amount")
            .ValueAxisNumberFormat("0.0", sourceLinked: true)
            .ValueAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.FromRgb(0xC0, 0xC0, 0xC0), lineWidth: OfficeLength.Points(0.5))
            .CategoryAxisLabelRotation(-45)
            .ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands")
            .DataLabels(showValue: true, showCategoryName: true)
            .DataLabelPosition(OfficeChartDataLabelPosition.OutsideEnd)
            .DataLabelSeparator("|")
            .SetSeriesDataLabelForPoint(0, 1, showValue: false, numberFormat: "0%")
            .SetSeriesDataLabelShapeStyle(0, fillColor: OfficeColor.FromRgb(0xFF, 0xF2, 0xCC), noLine: true);
    }

    private static byte[] CreateDeck() {
        using var presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddChart().Title("Sales");
        return presentation.ToBytes();
    }
}
