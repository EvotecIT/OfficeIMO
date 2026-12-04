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
        chart.SetTitle("Revenue\nby quarter")
            .SetTitleTextStyle(fontSize: OfficeLength.Points(18), bold: true, color: OfficeColor.Accent2)
            .SetLegend(OfficeChartLegendPosition.Bottom, overlay: true)
            .SetLegendTextStyle(italic: true, fontFamily: "Arial")
            .SetValueAxisTitle("Amount")
            .SetValueAxisNumberFormat("0.0", sourceLinked: true)
            .SetValueAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.FromRgb(0xC0, 0xC0, 0xC0), lineWidth: OfficeLength.Points(0.5))
            .SetCategoryAxisLabelRotation(-45)
            .SetValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands")
            .SetDataLabels(showValue: true, showCategoryName: true)
            .SetDataLabelPosition(OfficeChartDataLabelPosition.OutsideEnd)
            .SetDataLabelSeparator("|")
            .SetSeriesDataLabelForPoint(0, 1, showValue: false, numberFormat: "0%")
            .SetSeriesDataLabelShapeStyle(0, fillColor: OfficeColor.FromRgb(0xFF, 0xF2, 0xCC), noLine: true);
    }

    private static byte[] CreateDeck() {
        using var presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddChart().SetTitle("Sales");
        return presentation.ToBytes();
    }
}
