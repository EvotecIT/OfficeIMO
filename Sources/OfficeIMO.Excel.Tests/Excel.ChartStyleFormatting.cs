using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

/// <summary>
/// Excel opens a chart as one of its style only when the chart stores the complete formatting of the style. Leaving out
/// one empty effect list is enough for it to use the old style 2.
/// </summary>
public sealed class ExcelChartStyleFormattingTests {
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, false)]
    [InlineData(OfficeChartType.ColumnClustered, true)]
    [InlineData(OfficeChartType.BarStacked, false)]
    [InlineData(OfficeChartType.Line, true)]
    [InlineData(OfficeChartType.Area, false)]
    [InlineData(OfficeChartType.Scatter, true)]
    [InlineData(OfficeChartType.Scatter, false)]
    [InlineData(OfficeChartType.Radar, false)]
    [InlineData(OfficeChartType.Pie, true)]
    [InlineData(OfficeChartType.Doughnut, false)]
    [InlineData(OfficeChartType.Column3DClustered, false)]
    [InlineData(OfficeChartType.Line3D, false)]
    public void APresetWritesAllFormattingOfItsStyle(OfficeChartType type, bool appliedLater) {
        C.ChartSpace space = Save(chart => { if (appliedLater) chart.ApplyStylePreset(); }, type, preset: !appliedLater);
        C.PlotArea plot = space.Descendants<C.PlotArea>().Single();
        C.Title title = space.Descendants<C.Title>().Single();
        C.Legend legend = space.Descendants<C.Legend>().Single();
        OpenXmlElement[] axes = plot.Elements().Where(element => element is C.CategoryAxis or C.ValueAxis).ToArray();
        bool slices = type is OfficeChartType.Pie or OfficeChartType.Doughnut;
        OpenXmlElement[] drawn = slices ? plot.Descendants<C.DataPoint>().ToArray<OpenXmlElement>()
            : plot.Descendants().Where(element => element.LocalName == "ser").ToArray();

        Assert.Equal(slices ? 3 : 2, drawn.Length);
        Assert.Equal(slices ? 0 : 2, axes.Length);
        foreach (OpenXmlElement element in new OpenXmlElement[] { space, plot, title, legend }.Concat(axes).Concat(drawn).Concat(plot.Descendants<C.MajorGridlines>())) {
            OpenXmlElement shape = Assert.Single(element.ChildElements, child => child.LocalName == "spPr");
            Assert.Single(shape.Elements<A.EffectList>());
            Assert.Single(shape.Elements<A.Outline>());
        }
        Assert.Equal(new[] { "accent1", "accent2" }, drawn.Take(2).Select(element => element.Descendants<A.SchemeColor>().First().Val!.InnerText));
        foreach (C.Marker marker in space.Descendants<C.Marker>().Where(marker => marker.Symbol?.Val?.Value != C.MarkerStyleValues.None && marker.Parent!.LocalName == "ser")) {
            Assert.Equal((byte)5, marker.Size!.Val!.Value);
            Assert.Single(marker.ChartShapeProperties!.Elements<A.SolidFill>());
            Assert.Equal(9525, marker.ChartShapeProperties!.GetFirstChild<A.Outline>()!.Width!.Value);
            Assert.Single(marker.ChartShapeProperties!.Elements<A.EffectList>());
        }
        if (type is OfficeChartType.Scatter) Assert.Equal(2, space.Descendants<C.Marker>().Count());
        Assert.Equal(slices, plot.Descendants<C.ShowLeaderLines>().Any(item => item.Val!.Value && item.Parent!.Parent!.LocalName != "ser"));
        if (type is OfficeChartType.Column3DClustered or OfficeChartType.Line3D) Assert.All(drawn, element => {
            OpenXmlElement shape = element.ChildElements.Single(child => child.LocalName == "spPr");
            Assert.Single(shape.Elements<A.SolidFill>());
            Assert.Single(shape.Elements<A.Shape3DType>());
        });
        // The text sizes of Excel; Word and PowerPoint have larger ones.
        Assert.Equal(1400, Assert.Single(title.Descendants<A.DefaultRunProperties>()).FontSize!.Value);
        Assert.All(axes.Append(legend), element => Assert.Equal(900, Assert.Single(element.Elements<C.TextProperties>()).Descendants<A.DefaultRunProperties>().Single().FontSize!.Value));
        Assert.All(axes, axis => Assert.Equal(-60000000, axis.Elements<C.TextProperties>().Single().BodyProperties!.Rotation!.Value));
    }

    [Fact]
    public void FormattingOfTheCallerStaysWhenAPresetIsApplied() {
        OfficeColor red = OfficeColor.FromRgb(192, 0, 0);
        void Format(ExcelChart chart) {
            chart.SetSeriesFillColor(0, red);
            chart.ChartAreaStyle(fillColor: OfficeColor.FromRgb(255, 242, 204));
            chart.TitleTextStyle(fontSize: OfficeLength.Points(20)).LegendTextStyle(fontSize: OfficeLength.Points(12));
        }

        foreach (C.ChartSpace space in new[] {
            Save(chart => { Format(chart); chart.ApplyStylePreset(); }, OfficeChartType.ColumnClustered, preset: false),
            Save(Format, OfficeChartType.ColumnClustered, preset: true)
        }) {
            C.BarChartSeries[] series = space.Descendants<C.BarChartSeries>().ToArray();
            Assert.Equal("C00000", series[0].ChartShapeProperties!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Equal(A.SchemeColorValues.Accent2, series[1].ChartShapeProperties!.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val!.Value);
            Assert.Equal("FFF2CC", space.GetFirstChild<C.ShapeProperties>()!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Equal(2000, space.Descendants<C.Title>().Single().Descendants<A.RunProperties>().Single().FontSize!.Value);
            Assert.Equal(1200, space.Descendants<C.Legend>().Single().Descendants<A.DefaultRunProperties>().Single().FontSize!.Value);
        }
    }

    [Fact]
    public void WhatIsAddedToAStyledChartGetsItsStyle() {
        C.ChartSpace space = Save(chart => {
            chart.UpdateData(Data(3));
            chart.Title("Renamed").ValueAxisTitle("Orders").ValueAxisGridlines(showMajor: true, showMinor: true);
            chart.SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowValue = true });
        }, OfficeChartType.ColumnClustered, preset: true);

        Assert.Equal(new[] { "accent1", "accent2", "accent3" }, space.Descendants<C.BarChartSeries>()
            .Select(series => series.ChartShapeProperties!.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val!.InnerText));
        C.ValueAxis axis = space.Descendants<C.ValueAxis>().Single();
        Assert.Equal(-5400000, axis.GetFirstChild<C.Title>()!.Descendants<A.BodyProperties>().Single().Rotation!.Value);
        Assert.Equal(1000, axis.GetFirstChild<C.Title>()!.Descendants<A.DefaultRunProperties>().Single().FontSize!.Value);
        Assert.Single(axis.MinorGridlines!.ChartShapeProperties!.Elements<A.EffectList>());
        C.Title title = space.GetFirstChild<C.Chart>()!.Title!;
        Assert.Equal(A.TextAnchoringTypeValues.Center, title.Descendants<A.BodyProperties>().Single().Anchor!.Value);
        Assert.True(space.Descendants<C.BarChartSeries>().First().GetFirstChild<C.DataLabels>()!.Descendants<A.BodyProperties>().Single().AnchorCenter!.Value);
        Assert.Equal(900, space.Descendants<C.BarChartSeries>().First().GetFirstChild<C.DataLabels>()!.Descendants<A.DefaultRunProperties>().Single().FontSize!.Value);
    }

    [Theory]
    [InlineData("standard", false)]
    [InlineData("marker", false)]
    [InlineData("filled", true)]
    public void OnlyAFilledRadarIsDrawnFilled(string radarStyle, bool filled) {
        using var document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(OfficeChartType.Radar, Data(2), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        document["Results"].WorksheetPart.FirstPartOfKind(ExcelPartKind.Drawings).PartsOfKind(ExcelPartKind.Chart).Single().Root
            .Descendants(OfficeXmlNamespaces.Chart, "radarStyle").Single().SetAttribute("val", radarStyle);

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(filled, snapshot!.Layout!.FillRadarSeries);
    }

    [Fact]
    public void AnotherPresetReplacesTheFormattingOfTheFirst() {
        string Fill(string color) => "<a:solidFill><a:srgbClr val=\"" + color + "\"/></a:solidFill>";
        string Entry(string name, string fill, string run = "") => "<cs:" + name + "><cs:lnRef idx=\"0\"/><cs:fillRef idx=\"0\"/><cs:effectRef idx=\"0\"/><cs:fontRef idx=\"minor\"/>" +
            (fill.Length > 0 ? "<cs:spPr>" + fill + "</cs:spPr>" : "") + run + "</cs:" + name + ">";
        const string names = "xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        var other = new ExcelChartStylePreset("<cs:chartStyle " + names + " id=\"900\">" + Entry("chartArea", Fill("FFF2CC")) + Entry("title", "", "<cs:defRPr sz=\"2000\"/>") +
            Entry("dataPoint", "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>") + "</cs:chartStyle>",
            "<cs:colorStyle " + names + " meth=\"cycle\" id=\"11\"><a:schemeClr val=\"accent5\"/><a:schemeClr val=\"accent6\"/></cs:colorStyle>", 900, 11);

        C.ChartSpace space = Save(chart => chart.SetSeriesFillColor(1, OfficeColor.FromRgb(192, 0, 0)).ApplyStylePreset(other), OfficeChartType.ColumnClustered, preset: true);

        Assert.Equal("FFF2CC", space.GetFirstChild<C.ShapeProperties>()!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
        Assert.Equal(2000, space.Descendants<C.Title>().Single().Descendants<A.DefaultRunProperties>().Single().FontSize!.Value);
        C.BarChartSeries[] series = space.Descendants<C.BarChartSeries>().ToArray();
        Assert.Equal(A.SchemeColorValues.Accent5, series[0].ChartShapeProperties!.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val!.Value);
        Assert.Equal("C00000", series[1].ChartShapeProperties!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ALegendAddedAgainDoesNotCoverThePlot(bool preset) {
        C.ChartSpace space = Save(chart => chart.HideLegend().Legend(OfficeChartLegendPosition.Right), OfficeChartType.ColumnClustered, preset);
        Assert.False(space.Descendants<C.Legend>().Single().GetFirstChild<C.Overlay>()!.Val!.Value);

        space = Save(chart => chart.Legend(OfficeChartLegendPosition.Right, overlay: true).Legend(OfficeChartLegendPosition.Top), OfficeChartType.ColumnClustered, preset);
        Assert.True(space.Descendants<C.Legend>().Single().GetFirstChild<C.Overlay>()!.Val!.Value);
    }

    [Fact]
    public void AChartWithoutAPresetKeepsItsLook() {
        C.ChartSpace space = Save(_ => { }, OfficeChartType.ColumnClustered, preset: false);

        Assert.Empty(space.Descendants<A.EffectList>());
        Assert.All(space.Descendants<C.BarChartSeries>(), series => Assert.Null(series.ChartShapeProperties));
    }

    private static OfficeChartData Data(int series) => new(new[] { "1", "2", "3" },
        Enumerable.Range(1, series).Select(index => new OfficeSeries("Series " + index, new[] { index * 2D, index * 3D, index + 4D })).ToArray());

    private static C.ChartSpace Save(Action<ExcelChart> edit, OfficeChartType type, bool preset) {
        using var document = ExcelDocument.Create();
        if (preset) document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
        edit(document.AddSheet("Results").AddChart(type, Data(type is OfficeChartType.Pie or OfficeChartType.Doughnut ? 1 : 2),
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Title = "Results" }));
        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using SpreadsheetDocument saved = SpreadsheetDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(saved)
            // The short style that a test brings lacks entries the schema asks for.
            .Where(error => error.Part is not ChartStylePart).Select(error => error.Path?.XPath + ": " + error.Description));
        return (C.ChartSpace)saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!.CloneNode(true);
    }
}
