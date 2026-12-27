using System.IO.Compression;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

/// <summary>Draws the charts described in Documents/Charts/DataShapes/PROVENANCE.md, and charts as older programs store them.</summary>
public sealed class PowerPointChartDataShapesTests {
    private static string Fixture => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets",
        "Documents", "Charts", "DataShapes", "data-shapes.pptx");

    [Theory]
    [InlineData(1, "One,Two,Three,,")]
    [InlineData(2, "One,Two,Three")]
    [InlineData(3, "One,Two,Three,,")]
    [InlineData(4, "One,Two,Three,Four,Five")]
    public void TheAxisIsAsLongAsTheLongestSeries(int slide, string names) {
        Assert.Equal(names, string.Join(",", Read(slide).Data.Categories));
    }

    // Counted in PowerPoint's own export: a mark at each day, at each second week, and only at the start.
    [Theory]
    [InlineData(8, 30)]
    [InlineData(9, 30)]
    [InlineData(11, 3)]
    [InlineData(13, 1)]
    public void MinorMarksOfADateAxisFollowItsSteps(int slide, int expected) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(Read(slide, space => {
            foreach (C.MajorTickMark mark in space.Descendants<C.MajorTickMark>()) mark.Val = C.TickMarkValues.None;
        }));

        Assert.Equal(expected, drawing.Shapes.Count(item => item.Shape.Kind == OfficeShapeKind.Line && item.Shape.Width < 0.01D && item.Shape.Height is > 0D and < 6D));
    }

    [Fact]
    public void ThreeDimensionalBubblesAreShaded() {
        OfficeRadialGradient sphere = OfficeChartDrawingRenderer.Render(Read(19)).Shapes.Select(item => item.Shape.FillRadialGradient).OfType<OfficeRadialGradient>().Single();

        // Grey 128: lighter at the upper left, darker towards the far edge.
        Assert.True(sphere.StartX < 0.5D && sphere.StartY < 0.5D);
        Assert.True(sphere.Stops[0].Color.R > 180);
        Assert.True(sphere.Stops[sphere.Stops.Count - 1].Color.R < 60);
        Assert.DoesNotContain(OfficeChartDrawingRenderer.Render(Read(15)).Shapes, item => item.Shape.FillRadialGradient != null);
    }

    [Fact]
    public void AxesWithNegativeNumbersAreDrawnAndStayBoundWhenTheDataChanges() {
        using PowerPointDocument document = Edit(part => {
            foreach (OpenXmlElement element in part.ChartSpace!.Descendants().Where(item => item.LocalName is "axId" or "crossAx"))
                element.SetAttribute(new OpenXmlAttribute("val", string.Empty, "-" + element.GetAttribute("val", string.Empty).Value));
        });
        PowerPointChart chart = document.Slides[0].Charts.Single();
        Assert.NotEmpty(chart.ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

        chart.UpdateData(Data(5D));
        using var stream = new MemoryStream(document.ToBytes());
        using PowerPointDocument reopened = PowerPointDocument.Load(stream);
        PowerPointChart updated = reopened.Slides[0].Charts.Single();
        Assert.True(updated.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(5D, snapshot!.Data.Series[0].Values[0]);
        C.PlotArea plot = PowerPointPackageFixture.ReadChartSpace(updated).Descendants<C.PlotArea>().Single();
        string[] bound = plot.Elements<C.LineChart>().Single().Elements<C.AxisId>().Select(id => id.GetAttribute("val", string.Empty).Value!).OrderBy(id => id).ToArray();
        string[] axes = plot.Elements().Where(item => item.LocalName is "catAx" or "valAx").Select(axis => axis.Elements<C.AxisId>().Single().GetAttribute("val", string.Empty).Value!).OrderBy(id => id).ToArray();
        Assert.Equal(axes, bound);
    }

    // Hidden rows are left out, which needs the workbook behind the chart. Office 2007 betas used other namespaces for it.
    [Theory]
    [InlineData("http://schemas.openxmlformats.org/spreadsheetml/2006/5/main")]
    [InlineData("http://schemas.openxmlformats.org/spreadsheetml/2006/7/main")]
    public void WorkbooksFromBeforeOffice2007HideTheirRows(string spreadsheet) {
        using PowerPointDocument document = Edit(part => {
            EmbeddedPackagePart workbook = part.GetPartsOfType<EmbeddedPackagePart>().Single();
            using var bytes = new MemoryStream();
            using (Stream source = workbook.GetStream()) source.CopyTo(bytes);
            using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true)) {
                foreach (ZipArchiveEntry entry in archive.Entries.Where(item => item.FullName.StartsWith("xl/", StringComparison.Ordinal) && item.FullName.EndsWith(".xml", StringComparison.Ordinal)).ToArray()) {
                    string text;
                    using (var reader = new StreamReader(entry.Open())) text = reader.ReadToEnd();
                    text = text.Replace("http://schemas.openxmlformats.org/spreadsheetml/2006/main", spreadsheet);
                    if (entry.FullName.Contains("worksheets/")) text = System.Text.RegularExpressions.Regex.Replace(text, "(<(?:\\w+:)?row [^>]*?r=\"3\")", "$1 hidden=\"1\"");
                    string name = entry.FullName;
                    entry.Delete();
                    using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
                    writer.Write(text);
                }
            }
            bytes.Position = 0;
            workbook.FeedData(bytes);
        });

        Assert.True(document.Slides[0].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(new[] { "A", "C" }, snapshot!.Data.Categories);
    }

    [Fact]
    public void ALinkedWorkbookLeavesTheStoredPoints() {
        using PowerPointDocument document = Edit(part => {
            part.DeletePart(part.GetPartsOfType<EmbeddedPackagePart>().Single());
            part.ChartSpace!.GetFirstChild<C.ExternalData>()!.Id = part.AddExternalRelationship(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject", new Uri("file:///missing.xlsx")).Id;
        });

        Assert.True(document.Slides[0].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(new[] { "A", "B", "C" }, snapshot!.Data.Categories);
    }

    [Fact]
    public void ABrokenWorkbookReferenceIsNotTakenForALinkedWorkbook() {
        using PowerPointDocument document = Edit(part => {
            part.DeletePart(part.GetPartsOfType<EmbeddedPackagePart>().Single());
            part.ChartSpace!.GetFirstChild<C.ExternalData>()!.Id = "missing";
        });

        Assert.False(document.Slides[0].Charts.Single().TryGetOfficeSnapshot(out _));
        Assert.Contains(document.Slides[0].ToImage().Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart);
    }

    // The paint of an underline that is not there and a typeface for East Asian text change nothing in a chart with Latin text.
    [Fact]
    public void UnusedTextSettingsAreIgnored() {
        using PowerPointDocument document = Edit(part => {
            foreach (C.TextProperties own in part.ChartSpace!.Descendants<C.TextProperties>().ToArray()) own.Remove();
            part.ChartSpace.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(
                new A.UnderlineFill(new A.SolidFill(new A.RgbColorModelHex { Val = "FFFFFF" })), new A.LatinFont { Typeface = "Arial" },
                new A.EastAsianFont { Typeface = "DejaVu Sans" }) { FontSize = 1800 }))), true);
        });

        Assert.True(document.Slides[0].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(18D, snapshot!.Layout.AxisLabelFontSize.ToPoints());
    }

    private static OfficeChartData Data(double first) => new(new[] { "A", "B", "C" }, new[] { new OfficeSeries("Total", new[] { first, 2D, 3D }) });

    private static PowerPointDocument Edit(Action<ChartPart> edit) {
        using PowerPointDocument document = PowerPointDocument.Create();
        document.AddSlide().AddChart(OfficeChartType.Line, Data(1D));
        return PowerPointPackageFixture.LoadEdited(document, package => edit(package.PresentationPart!.SlideParts.Single().ChartParts.Single()));
    }

    private static OfficeChartSnapshot Read(int slide, Action<C.ChartSpace>? edit = null) {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        PowerPointChart chart = document.Slides[slide - 1].Charts.Single();
        if (edit != null) PowerPointPackageFixture.EditChartSpace(chart, edit);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        return snapshot!;
    }
}
