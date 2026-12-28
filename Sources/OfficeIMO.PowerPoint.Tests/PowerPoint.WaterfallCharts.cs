using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Compares waterfall charts with the PowerPoint export described in Documents/Charts/Waterfall/PROVENANCE.md.</summary>
public sealed class PowerPointWaterfallChartTests {
    private static readonly string Fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "Waterfall", "waterfall.pptx");

    // Pixels of the 960 x 540 slide with the colours of the PowerPoint export.
    [Theory]
    [InlineData(1, 201, 410, "196B24")] // a total
    [InlineData(1, 301, 360, "156082")] // an increase
    [InlineData(1, 301, 400, "FFFFFF")] // below it
    [InlineData(1, 499, 314, "E97132")] // a decrease
    [InlineData(4, 790, 325, "196B24")] // a total below zero
    [InlineData(4, 442, 388, "E97132")] // a decrease that starts below zero
    [InlineData(7, 538, 443, "196B24")] // a total that differs from the running sum
    [InlineData(8, 201, 440, "7030A0")] // the fill of the series
    [InlineData(8, 301, 360, "00B050")] // the fill of one column
    [InlineData(10, 251, 363, "C00000")] // a connector line in the colour of the series
    [InlineData(5, 450, 273, "FFFFFF")] // connector lines turned off
    [InlineData(22, 361, 300, "FFFFFF")] // the axis starts at zero, so small steps are thin
    [InlineData(25, 670, 281, "156082")] // a change of zero is a thin line
    [InlineData(27, 499, 311, "E97132")] // the first of two series
    [InlineData(27, 699, 365, "E97132")] // the second one has a running sum of its own
    public void ColumnsStandWhereOfficeDrawsThem(int number, int x, int y, string expected) {
        OfficeImageExportResult image = Render(number);

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        OfficeColor actual = raster!.GetPixel(x, y), wanted = OfficeColor.Parse("#" + expected);
        Assert.True(Math.Abs(actual.R - wanted.R) <= 12 && Math.Abs(actual.G - wanted.G) <= 12 && Math.Abs(actual.B - wanted.B) <= 12,
            $"{actual.ToRgbHex()} instead of {expected}");
    }

    // The picture stands for everything in the choice, so it stays when one of the charts is not drawn.
    [Theory]
    [InlineData("waterfall", 2)]
    [InlineData("regionMap", 0)]
    public void AllChartsOfAChoiceAreDrawnOrNone(string secondLayout, int charts) {
        byte[] deck = PackageEntries.RewriteXml(File.ReadAllBytes(Fixture), "ppt/charts/chart2.xml", root =>
            root.Descendants().Single(element => element.Name.LocalName == "series").SetAttributeValue("layoutId", secondLayout));
        deck = PackageEntries.RewriteXml(deck, "ppt/slides/_rels/slide1.xml.rels", root => {
            var second = new System.Xml.Linq.XElement(root.Elements().Last());
            second.SetAttributeValue("Id", "rId3");
            second.SetAttributeValue("Target", "../charts/chart2.xml");
            root.Add(second);
        });
        deck = PackageEntries.RewriteXml(deck, "ppt/slides/slide1.xml", root => {
            System.Xml.Linq.XElement first = root.Descendants().Single(element => element.Name.LocalName == "graphicFrame");
            var second = new System.Xml.Linq.XElement(first);
            second.Descendants().Single(element => element.Name.LocalName == "cNvPr").SetAttributeValue("id", "4");
            second.Descendants().Single(element => element.Name.LocalName == "chart").Attributes().Single(item => item.Name.LocalName == "id").Value = "rId3";
            first.AddAfterSelf(second);
            var picture = new System.Xml.Linq.XElement(root.Descendants(root.Name.Namespace + "sp").First());
            root.Descendants().Single(element => element.Name.LocalName == "Fallback").Add(picture);
        });
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(deck));

        Assert.Equal(charts, document.Slides[0].ShownTopLevelShapes.OfType<PowerPointChart>().Count());
    }

    private static OfficeImageExportResult Render(int number) {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        return document.Slides[number - 1].ToImage();
    }
}
