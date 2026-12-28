using static OfficeIMO.OpenXml.Internal.OfficeChartXml;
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
            // Office draws a contour as a 3-D surface unless the view looks straight down.
            if (kinds[i] is OfficeChartType.SurfaceContour or OfficeChartType.SurfaceContourWireframe)
                Assert.Equal((sbyte)90, PowerPointPackageFixture.ReadChartSpace(chart).Descendants<DocumentFormat.OpenXml.Drawing.Charts.RotateX>().Single().Val!.Value);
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
    public void SplitPieCarriesSeriesPaintAndHidesEveryCategory() {
        using var deck = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Sales", new[] { 4d, 2d, 1d }) { ShowInLegend = false, Color = OfficeColor.Parse("#0B7FAB") }
        });
        var chart = deck.AddSlide().AddChart(OfficeChartType.PieOfPie, data);
        var root = PowerPointPackageFixture.ReadChartSpace(chart);
        var entries = root.Descendants<DocumentFormat.OpenXml.Drawing.Charts.LegendEntry>();
        Assert.Equal(new uint[] { 0, 1, 2 }, entries.Where(entry => entry.GetFirstChild<DocumentFormat.OpenXml.Drawing.Charts.Delete>()?.Val?.Value == true)
            .Select(entry => entry.Index!.Val!.Value));
        var series = Assert.Single(root.Descendants<DocumentFormat.OpenXml.Drawing.Charts.PieChartSeries>());
        Assert.Contains(series.Descendants<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>(), color => color.Val?.Value == "0B7FAB");
        var updated = new OfficeChartData(data.Categories, new[] { new OfficeSeries("Sales", new[] { 8d, 6d, 3d }) });
        chart.UpdateData(updated);
        var edited = PowerPointPackageFixture.ReadChartSpace(chart);
        Assert.Contains(edited.Descendants<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>(), color => color.Val?.Value == "0B7FAB");
        Assert.Equal(3, edited.Descendants<DocumentFormat.OpenXml.Drawing.Charts.LegendEntry>().Count());
        const int c = OfficeIMO.OpenXml.Internal.OfficeChartXml.NsC;
        var plot = chart.ChartSpaceNode.Child(c, "chart").Child(c, "plotArea").Child(c, "ofPieChart");
        plot.AppendNew(c, "splitType").SetAttribute("val", "cust");
        var selection = plot.AppendNew(c, "custSplit");
        selection.AppendNew(c, "secondPiePt").SetAttribute("val", "1");
        selection.AppendNew(c, "secondPiePt").SetAttribute("val", "2");
        chart.MarkChartEdited();
        chart.UpdateData(new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Sales", new[] { 9d, 3d }) }));
        var shortened = PowerPointPackageFixture.ReadChartSpace(chart);
        var selected = Assert.Single(shortened.Descendants().Where(node => node.LocalName == "secondPiePt"));
        Assert.Equal("1", selected.GetAttribute("val", "").Value);
        var shorter = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Sales", new[] { 9d, 3d }) { ChartType = OfficeChartType.BarOfPie }
        });
        OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartWriter.UpdateSharedChartData(chart.SharedChartPart, shorter, OfficeChartType.PieOfPie);
        plot = chart.ChartSpaceNode.Child(c, "chart").Child(c, "plotArea").Child(c, "ofPieChart");
        Assert.Equal("bar", plot.Child(c, "ofPieType").Attribute("val"));
        Assert.Equal("1", Assert.Single(plot.Child(c, "custSplit").Children(c, "secondPiePt").ToList()).Attribute("val"));
        var saved = PowerPointPackageFixture.ReadChartSpace(chart);
        Assert.Contains(saved.Descendants<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>(), color => color.Val?.Value == "0B7FAB");
    }

    [Fact]
    public void SharedFramesAndLinkedTitlesKeepTheirOriginalChartData() {
        using var deck = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });
        var chart = deck.AddSlide().AddChart(OfficeChartType.Funnel, data, new OfficeChartOptions { Title = "Sales" });
        var shared = PackageEntries.RewriteXml(deck.ToBytes(), "ppt/slides/slide1.xml", root => {
            var frame = root.Descendants(root.Name.Namespace + "graphicFrame").Single();
            var copy = new System.Xml.Linq.XElement(frame);
            copy.Descendants(root.Name.Namespace + "cNvPr").Single().SetAttributeValue("id", 100);
            frame.AddAfterSelf(copy);
        });
        using var loaded = PowerPointDocument.Load(new MemoryStream(shared));
        Assert.Equal(2, loaded.Slides[0].Charts.Count);
        foreach (var item in loaded.Slides[0].Charts) {
            Assert.Throws<NotSupportedException>(() => item.UpdateData(data));
            Assert.Throws<NotSupportedException>(() => item.Title = "Shared");
            Assert.Throws<NotSupportedException>(() => item.Title = null);
            Assert.Equal("Sales", item.Title);
        }

        var wrapped = PackageEntries.RewriteXml(shared, "ppt/slides/slide1.xml", root => {
            var second = root.Descendants(root.Name.Namespace + "graphicFrame").Last();
            System.Xml.Linq.XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            second.ReplaceWith(new System.Xml.Linq.XElement(mc + "AlternateContent",
                new System.Xml.Linq.XElement(mc + "Fallback", second)));
        });
        using var compatible = PowerPointDocument.Load(new MemoryStream(wrapped));
        Assert.Throws<NotSupportedException>(() => compatible.Slides[0].Charts[0].Title = "Shared");

        const string cx = PowerPointChart.Cx;
        var tx = chart.ChartSpaceNode.Child(cx, "chart").Child(cx, "title").Child(cx, "tx");
        tx.FirstChild.Remove();
        var linked = tx.Append(tx.CreateElement(cx, "txData", "cx"));
        linked.Append(linked.CreateElement(cx, "f", "cx")).SetInnerText("Sheet1!$B$1");
        linked.Append(linked.CreateElement(cx, "v", "cx")).SetInnerText("Sales");
        chart.MarkChartEdited();
        Assert.Equal(PowerPointImportedChartSupport.PreservationOnly, chart.InspectImportedContent().Support);
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(data));
        var plot = chart.ChartSpaceNode.Child(cx, "chart").Child(cx, "plotArea");
        var axis = plot.Append(plot.CreateElement(cx, "axis", "cx"));
        axis.Append(tx.Parent.Clone());
        chart.Title = "Literal";
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(data));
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
        Assert.Equal(PowerPointImportedChartSupport.EditableAndRenderable, chart.InspectImportedContent().Support);
        chart.UpdateData(snapshot.Data);

        // Several series in one treemap are not drawn.
        var treemap = deck.AddSlide().AddChart(OfficeChartType.Treemap, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("One", new[] { 1d, 2d }), new OfficeSeries("Two", new[] { 3d, 4d }) }));
        Assert.Equal(PowerPointImportedChartSupport.EditableWithoutRendering, treemap.InspectImportedContent().Support);
        Assert.False(global::OfficeIMO.PowerPoint.LegacyPpt.Write.LegacyPptWriter.TryRenderChartPicture(treemap, out _, out var reason));
        Assert.Contains("several series", reason);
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
        Assert.Equal(PowerPointImportedChartSupport.EditableAndRenderable, chart.InspectImportedContent().Support);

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
