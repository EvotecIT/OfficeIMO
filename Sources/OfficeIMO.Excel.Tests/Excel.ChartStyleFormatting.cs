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
    [InlineData(OfficeChartType.Pie, false)]
    [InlineData(OfficeChartType.Doughnut, true)]
    public void SlicesTakeOverTheFillOfTheirSeries(OfficeChartType type, bool appliedLater) {
        C.DataPoint[] Slices(Action<ExcelChart> edit) => Save(chart => { edit(chart); if (appliedLater) chart.ApplyStylePreset(); }, type, preset: !appliedLater)
            .Descendants<C.DataPoint>().ToArray();

        Assert.All(Slices(chart => chart.SetSeriesNoFill(0)), slice => Assert.Single(slice.GetFirstChild<C.ChartShapeProperties>()!.Elements<A.NoFill>()));
        Assert.All(Slices(chart => chart.SetSeriesLineColor(0, OfficeColor.FromRgb(192, 0, 0), OfficeLength.Points(2))), slice => {
            A.Outline line = slice.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
            Assert.Equal(25400, line.Width!.Value);
            Assert.Equal("C00000", line.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
        });

        C.DataPoint[] slices = Slices(chart => chart.SetDataPointStyle(0, 1, new OfficeChartPointStyle(fillColor: OfficeColor.FromRgb(0, 128, 0)))
            .SetSeriesFillColor("Series 1", OfficeColor.FromRgb(192, 0, 0)));
        Assert.Equal(new[] { "C00000", "008000", "C00000" }, slices.OrderBy(slice => slice.Index!.Val!.Value)
            .Select(slice => slice.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex?.Val?.Value));
    }

    [Fact]
    public void ChartsOfCellsWithoutStoredValuesGetTheirSlicesAndMarkers() {
        using var document = ExcelDocument.Create();
        document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
        ExcelSheet sheet = document.AddSheet("Results");
        sheet.Range("A1:C4").Values(new object?[,] { { "X", "Y", "Z" }, { 1, 2, 3 }, { 2, 4, 5 }, { 3, 6, 9 } });
        sheet.AddChart(OfficeChartType.Pie, new ExcelChartDataRange("Results", 1, 1, 3, 1), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
        sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Y", "A2:A4", "B2:B4") }),
            new OfficeIMO.Excel.ExcelChartOptions { Row = 20, Column = 5 });
        using var stream = new MemoryStream();
        document.Save(stream);
        using SpreadsheetDocument saved = SpreadsheetDocument.Open(stream, false);
        C.ChartSpace[] charts = saved.WorkbookPart!.WorksheetParts.SelectMany(part => part.DrawingsPart?.ChartParts ?? Array.Empty<ChartPart>()).Select(part => part.ChartSpace!).ToArray();

        C.PieChart pie = charts.SelectMany(chart => chart.Descendants<C.PieChart>()).Single();
        Assert.Empty(pie.Descendants<C.Values>().Single().Descendants<C.PointCount>());
        Assert.Equal(new[] { "accent1", "accent2", "accent3" }, pie.Descendants<C.DataPoint>().Select(slice => slice.Descendants<A.SchemeColor>().First().Val!.InnerText));
        C.Marker marker = charts.SelectMany(chart => chart.Descendants<C.ScatterChartSeries>()).Single().GetFirstChild<C.Marker>()!;
        Assert.Equal(C.MarkerStyleValues.Circle, marker.Symbol!.Val!.Value);
        Assert.Single(marker.ChartShapeProperties!.Elements<A.SolidFill>());
    }

    [Fact]
    public void ASeriesThatBecomesALineGetsTheLineOfTheStyle() {
        OfficeChartData Mixed(OfficeChartType second) => new(new[] { "1", "2", "3" }, new[] {
            new OfficeSeries("A", new[] { 1D, 2D, 3D }) { ChartType = OfficeChartType.ColumnClustered }, new OfficeSeries("B", new[] { 2D, 4D, 3D }) { ChartType = second },
            new OfficeSeries("C", new[] { 5D, 4D, 3D }) { ChartType = OfficeChartType.Line } });
        using var document = ExcelDocument.Create();
        document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
        ExcelSheet sheet = document.AddSheet("Results");
        sheet.AddChart(OfficeChartType.ColumnClustered, Mixed(OfficeChartType.ColumnClustered), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 }).UpdateData(Mixed(OfficeChartType.Line));
        using var stream = new MemoryStream();
        document.Save(stream);
        using SpreadsheetDocument saved = SpreadsheetDocument.Open(stream, false);
        C.LineChartSeries[] lines = saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.LineChartSeries>().OrderBy(line => line.Index!.Val!.Value).ToArray();

        Assert.Equal(new[] { "accent2", "accent3" }, lines.Select(line => line.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val!.InnerText));
        Assert.All(lines, line => Assert.Single(line.GetFirstChild<C.ChartShapeProperties>()!.Elements<A.EffectList>()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TrendLinesAndPointLabelsAreFormattedInAnyOrder(bool appliedLater) {
        C.ChartSpace space = Save(chart => {
            chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear)).SetSeriesDataLabels(0, 0, new OfficeChartDataLabelTemplate { ShowValue = true });
            if (appliedLater) chart.ApplyStylePreset();
        }, OfficeChartType.Scatter, preset: !appliedLater);

        Assert.Equal(A.SchemeColorValues.Accent1, space.Descendants<C.Trendline>().Single().GetFirstChild<C.ChartShapeProperties>()!.Descendants<A.SchemeColor>().Single().Val!.Value);
        Assert.Equal(900, space.Descendants<C.DataLabel>().Single().Descendants<A.DefaultRunProperties>().Single().FontSize!.Value);
    }

    [Fact]
    public void AnAddedSeriesGetsItsOwnColorBesideAChangedOne() {
        C.ChartSpace space = Save(chart => chart.SetSeriesLineColor(1, OfficeColor.FromRgb(192, 0, 0)).SetSeriesTrendline(1, new OfficeChartTrendline(OfficeChartTrendlineType.Linear)).UpdateData(Data(3)), OfficeChartType.ColumnClustered, preset: true);

        Assert.Equal(new[] { "accent1", "accent2", "accent3" }, space.Descendants<C.BarChartSeries>()
            .Select(series => series.ChartShapeProperties!.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val!.InnerText));
        Assert.Equal(new[] { "accent2", "accent3" }, space.Descendants<C.Trendline>().Select(line => line.Descendants<A.SchemeColor>().Single().Val!.InnerText));
    }

    [Fact]
    public void ColumnsThatVaryInColorGetTheColorsOfTheStyle() {
        C.ChartSpace space = SaveEdited(native => {
            native.Descendants<C.VaryColors>().First().Val = true;
            native.Descendants<C.BarChartSeries>().Last().Remove();
        });

        Assert.Equal(new[] { "accent1", "accent2", "accent3" }, space.Descendants<C.DataPoint>()
            .Select(point => point.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val!.InnerText));
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.BarClustered)]
    [InlineData(OfficeChartType.Column3DClustered)]
    public void ASecondSeriesEndsTheVaryingColors(OfficeChartType type) {
        using var document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(type, Data(1), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
            C.ChartSpace space = package.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!;
            space.Descendants<C.VaryColors>().Single().Val = true;
            ((OpenXmlCompositeElement)space.Descendants().Single(element => element.LocalName == "ser")).AddChild(new C.DataPoint(new C.Index { Val = 1 },
                new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "C00000" }))), true);
        });
        ExcelChart chart = edited["Results"].Charts.Single();
        chart.ApplyStylePreset();
        chart.UpdateData(Data(2));

        using var stream = new MemoryStream();
        edited.Save(stream);
        using SpreadsheetDocument saved = SpreadsheetDocument.Open(stream, false);
        OpenXmlElement[] series = saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!
            .Descendants().Where(element => element.LocalName == "ser").ToArray();
        Assert.Equal(new[] { "accent1", "accent2" }, series.Select(item => item.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val!.InnerText));
        C.DataPoint own = Assert.Single(series[0].Elements<C.DataPoint>());
        Assert.Equal(1U, own.Index!.Val!.Value);
        Assert.Equal("C00000", own.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
        Assert.Empty(series[1].Descendants<A.SchemeColor>().Where(color => color.Val!.InnerText is "accent1" or "accent3"));
    }

    // A shape has either a list or a graph of effects, and a line either a preset or a custom dash.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PointsKeepTheirKindOfEffectsAndDashes(bool pointHasList) {
        using var document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(OfficeChartType.ColumnClustered, Data(1), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
            C.ChartSpace space = package.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!;
            space.Descendants<C.VaryColors>().Single().Val = true;
            space.Descendants<C.BarChartSeries>().Single().AddChild(new C.DataPoint(new C.Index { Val = 1 }, new C.ChartShapeProperties(
                new A.Outline(new A.CustomDash(new A.DashStop { DashLength = 300000, SpaceLength = 100000 })), pointHasList ? new A.EffectList() : new A.EffectDag())), true);
            space.Descendants<C.BarChartSeries>().Single().AddChild(new C.ChartShapeProperties(
                new A.Outline(new A.PresetDash { Val = A.PresetLineDashValues.Dash }), pointHasList ? new A.EffectDag() : new A.EffectList()), true);
        });
        edited.Sheets[0].Charts.Single().ApplyStylePreset().UpdateData(Data(2));
        using SpreadsheetDocument saved = SpreadsheetDocument.Open(new MemoryStream(edited.ToBytes()), false);
        C.BarChartSeries first = saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!
            .Descendants<C.BarChartSeries>().First();
        C.ChartShapeProperties look = first.Elements<C.DataPoint>().Single(point => point.Index!.Val!.Value == 1).GetFirstChild<C.ChartShapeProperties>()!;

        Assert.Equal(pointHasList ? 0 : 1, look.Elements<A.EffectDag>().Count());
        Assert.Equal(pointHasList ? 1 : 0, look.Elements<A.EffectList>().Count());
        Assert.Single(look.Descendants<A.CustomDash>());
        Assert.Empty(look.Descendants<A.PresetDash>());
    }

    [Fact]
    public void OwnFontsOfOtherScriptsStay() {
        C.ChartSpace space = SaveEdited(native => native.Descendants<C.Legend>().Single().AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
            new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(new A.EastAsianFont { Typeface = "MS Gothic" })))), true));

        A.DefaultRunProperties run = space.Descendants<C.Legend>().Single().Descendants<A.DefaultRunProperties>().Single();
        Assert.Equal("MS Gothic", run.GetFirstChild<A.EastAsianFont>()!.Typeface!.Value);
        Assert.Equal("+mn-lt", run.GetFirstChild<A.LatinFont>()!.Typeface!.Value);
    }

    [Fact]
    public void SlicesOutsideTheDataGetTheColorsOfAnotherPreset() {
        OfficeChartData Slices(int count) => new(Enumerable.Range(1, count).Select(index => "S" + index).ToArray(), new[] { new OfficeSeries("A", Enumerable.Range(1, count).Select(index => (double)index).ToArray()) });
        const string names = "xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        var other = new ExcelChartStylePreset("<cs:chartStyle " + names + " id=\"900\"><cs:dataPoint><cs:lnRef idx=\"0\"/><cs:fillRef idx=\"1\"><cs:styleClr val=\"auto\"/></cs:fillRef><cs:effectRef idx=\"0\"/><cs:fontRef idx=\"minor\"/></cs:dataPoint></cs:chartStyle>",
            "<cs:colorStyle " + names + " meth=\"cycle\" id=\"11\"><a:schemeClr val=\"accent6\"/></cs:colorStyle>", 900, 11);

        C.ChartSpace space = Save(chart => chart.UpdateData(Slices(2)).ApplyStylePreset(other).UpdateData(Slices(3)), OfficeChartType.Pie, preset: true);

        Assert.Equal(new[] { "accent6", "accent6", "accent6" }, space.Descendants<C.DataPoint>().Select(slice => slice.Descendants<A.SchemeColor>().First().Val!.InnerText));
    }

    [Fact]
    public void ClassicWaterfallLabelsGetTheTextOfTheStyle() {
        using var document = ExcelDocument.Create();
        document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
        document.AddSheet("Results").AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Change", new[] { 5D, -2D }) }),
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, UseClassicChart = true });
        using var stream = new MemoryStream();
        document.Save(stream);
        using SpreadsheetDocument saved = SpreadsheetDocument.Open(stream, false);
        C.DataLabel[] labels = saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.DataLabel>().ToArray();

        Assert.True(labels.Length >= 2);
        Assert.All(labels, label => Assert.Equal(900, label.Descendants<A.DefaultRunProperties>().Single().FontSize!.Value));
    }

    [Fact]
    public void ARefusedChangeKeepsTheLookOfTheSlices() {
        C.ChartSpace space = Save(chart => Assert.ThrowsAny<Exception>(() => chart.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Fixed))), OfficeChartType.Pie, preset: true);

        Assert.Equal(new[] { "accent1", "accent2", "accent3" }, space.Descendants<C.DataPoint>()
            .Select(slice => slice.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val!.InnerText));
    }

    [Fact]
    public void AnotherPresetReplacesTheLineWidthAndMarkersOfTheFirst() {
        const string names = "xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        var other = new ExcelChartStylePreset("<cs:chartStyle " + names + " id=\"900\"><cs:dataPointLine><cs:lnRef idx=\"0\"/><cs:fillRef idx=\"1\"/><cs:effectRef idx=\"0\"/><cs:fontRef idx=\"minor\"/>" +
            "<cs:spPr><a:ln w=\"50800\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"dash\"/></a:ln></cs:spPr></cs:dataPointLine><cs:dataPointMarkerLayout symbol=\"diamond\" size=\"9\"/></cs:chartStyle>",
            "<cs:colorStyle " + names + " meth=\"cycle\" id=\"11\"><a:schemeClr val=\"accent5\"/></cs:colorStyle>", 900, 11);

        C.ChartSpace space = Save(chart => chart.SetSeriesLineColor(0, OfficeColor.FromRgb(192, 0, 0)).ApplyStylePreset(other), OfficeChartType.Scatter, preset: true);

        A.Outline line = space.Descendants<C.ScatterChartSeries>().First().GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
        Assert.Equal("C00000", line.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
        Assert.Equal(50800, line.Width!.Value);
        Assert.Equal(A.PresetLineDashValues.Dash, line.GetFirstChild<A.PresetDash>()!.Val!.Value);
        Assert.Equal(2, space.Descendants<C.Marker>().Count());
        Assert.All(space.Descendants<C.Marker>(), marker => {
            Assert.Equal((byte)9, marker.Size!.Val!.Value);
            Assert.Equal(C.MarkerStyleValues.Diamond, marker.Symbol!.Val!.Value);
        });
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

    // Changes the XML of a column chart without a preset, applies the preset and returns what is saved.
    private static C.ChartSpace SaveEdited(Action<C.ChartSpace> edit) {
        using var document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(OfficeChartType.ColumnClustered, Data(2), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Title = "Results" });
        using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => edit(package.WorkbookPart!.WorksheetParts
            .Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!));
        edited["Results"].Charts.Single().ApplyStylePreset();
        using var stream = new MemoryStream();
        edited.Save(stream);
        using SpreadsheetDocument saved = SpreadsheetDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(saved).Select(error => error.Path?.XPath + ": " + error.Description));
        return (C.ChartSpace)saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!.CloneNode(true);
    }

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
