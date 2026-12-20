using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointExtendedCharts {
    [Fact]
    public void NativeChartsKeepTheirWorkbookAndEditedValues() {
        OfficeChartType[] kinds = {
            OfficeChartType.Column3DClustered, OfficeChartType.Column3DStacked100, OfficeChartType.Bar3DClustered,
            OfficeChartType.Bar3DStacked, OfficeChartType.Bar3DStacked100, OfficeChartType.Area3DStacked,
            OfficeChartType.Area3DStacked100, OfficeChartType.Stock, OfficeChartType.Surface, OfficeChartType.SurfaceWireframe,
            OfficeChartType.SurfaceContour, OfficeChartType.SurfaceContourWireframe, OfficeChartType.PieOfPie,
            OfficeChartType.BarOfPie, OfficeChartType.Funnel, OfficeChartType.Waterfall, OfficeChartType.BoxWhisker,
            OfficeChartType.Treemap, OfficeChartType.Sunburst
        };
        static OfficeChartData Data(OfficeChartType kind, double high) {
            var series = new[] {
                new OfficeSeries("High", new[] { high, 7d, 6d, 8d }),
                new OfficeSeries("Low", new[] { 1d, 3d, 2d, 1d }),
                new OfficeSeries("Close", new[] { 5d, 6d, 4d, 3d })
            };
            return new OfficeChartData(new[] { "A", "B", "C", "D" },
                series.Take(kind is OfficeChartType.Stock or OfficeChartType.Surface or OfficeChartType.SurfaceWireframe
                    or OfficeChartType.SurfaceContour or OfficeChartType.SurfaceContourWireframe ? 3 : 1));
        }

        using var deck = PowerPointDocument.Create();
        foreach (OfficeChartType kind in kinds)
            deck.AddSlide().AddChart(kind, Data(kind, 9), new OfficeChartOptions { Title = kind.ToString() });
        using var loaded = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        for (int i = 0; i < kinds.Length; i++)
            loaded.Slides[i].Charts.Single().UpdateData(Data(kinds[i], 17));
        byte[] saved = loaded.ToBytes();
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        for (int i = 0; i < kinds.Length; i++) {
            PowerPointChart chart = reopened.Slides[i].Charts.Single();
            Assert.Equal(kinds[i].ToString(), chart.Title);
            Assert.True(chart.TryGetOfficeSnapshot(out var snapshot), kinds[i].ToString());
            Assert.Equal(17d, snapshot.Data.Series[0].Values[0]);
            var report = chart.InspectImportedContent();
            Assert.Equal(kinds[i], report.NativeChartType);
            if (report.Family == "chartEx") Assert.Equal(kinds[i], snapshot.ChartType);
        }
        using var package = PresentationDocument.Open(new MemoryStream(saved), false);
        var validator = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365);
        Assert.Empty(validator.Validate(package).Select(error => error.Description + " " + error.Path?.XPath));
        foreach (SlidePart slide in package.PresentationPart!.SlideParts) {
            var chart = slide.Parts.Single(pair => pair.OpenXmlPart is ChartPart or ExtendedChartPart).OpenXmlPart;
            var workbook = chart.Parts.Select(pair => pair.OpenXmlPart).OfType<EmbeddedPackagePart>().Single();
            using var book = SpreadsheetDocument.Open(workbook.GetStream(), false);
            Assert.Empty(validator.Validate(book));
            Assert.Equal("17", book.WorkbookPart!.WorksheetParts.Single().Worksheet
                .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single(cell => cell.CellReference == "B2").CellValue!.Text);
        }
    }

    [Fact]
    public void LayoutChartWithUnnamedSeriesRefusesForeignWorksheetBindings() {
        using var deck = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("", new[] { 1d, 2d }) });
        var content = new PowerPointLayoutSlide { Title = "Changes" };
        content.Blocks.Add(new PowerPointLayoutChart(OfficeChartType.Waterfall, data));
        var slide = Assert.Single(PowerPointLayoutEngine.AddSlides(deck, content));
        var chart = Assert.Single(slide.Charts);
        chart.UpdateData(data);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Empty(snapshot.Data.Series.Single().Name);
        Assert.Equal(PowerPointImportedChartSupport.EditableWithoutRendering, chart.InspectImportedContent().Support);

        var workbook = Assert.Single(chart.SharedChartPart.EmbeddedPackages(2));
        using var buffer = new MemoryStream();
        using (var stream = workbook.OpenRead()) stream.CopyTo(buffer);
        byte[] extra = PackageEntries.RewriteXml(buffer.ToArray(), "xl/worksheets/sheet1.xml", root => {
            var ns = root.Name.Namespace;
            root.Descendants(ns + "row").First().Add(new System.Xml.Linq.XElement(ns + "c",
                new System.Xml.Linq.XAttribute("r", "D1"), new System.Xml.Linq.XElement(ns + "v", 29)));
        });
        workbook.Replace(extra);
        Assert.Equal(PowerPointImportedChartSupport.PreservationOnly, chart.InspectImportedContent().Support);
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(data));
        using var unchanged = new MemoryStream();
        using (var stream = workbook.OpenRead()) stream.CopyTo(unchanged);
        Assert.Equal(extra, unchanged.ToArray());
        workbook.Replace(buffer.ToArray());
        Assert.Equal(PowerPointImportedChartSupport.EditableWithoutRendering, chart.InspectImportedContent().Support);

        const string cx = PowerPointChart.Cx;
        var source = chart.ChartSpaceNode.Child(cx, "chartData").Child(cx, "data");
        source.Child(cx, "numDim").Child(cx, "f").SetInnerText("Sheet1!$D$2:$D$3");
        chart.MarkChartEdited();
        byte[] before = chart.ChartSpaceNode.OuterXml();
        Assert.Equal(PowerPointImportedChartSupport.PreservationOnly, chart.InspectImportedContent().Support);
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(data));
        Assert.Equal(before, chart.ChartSpaceNode.OuterXml());
    }
}
