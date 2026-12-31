using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Word;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests;

/// <summary>Stock, surface and the Office 2016 chart types authored through the shared chart contract.</summary>
public sealed class WordChartFamilyTests {
    private static readonly string[] Categories = { "Mon", "Tue", "Wed" };

    [Theory]
    [InlineData(3)]
    [InlineData(4)]
    public void StockChart_WritesHighLowLinesAndUpDownBarsForOpeningSeries(int seriesCount) {
        string[] names = seriesCount == 4 ? new[] { "Open", "High", "Low", "Close" } : new[] { "High", "Low", "Close" };
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Stock, Data(names, 0));

        using WordDocument reopened = Reload(document);
        reopened.Charts.Single().UpdateData(Data(names, 10));

        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        ChartPart part = saved.MainDocumentPart!.ChartParts.Single();
        Assert.Equal("application/vnd.openxmlformats-officedocument.drawingml.chart+xml", part.ContentType);
        C.StockChart stock = Assert.Single(part.ChartSpace!.Descendants<C.StockChart>());
        Assert.NotNull(stock.GetFirstChild<C.HighLowLines>());
        Assert.Equal(seriesCount == 4, stock.GetFirstChild<C.UpDownBars>() != null);
        Assert.Equal(names, stock.Elements<C.LineChartSeries>().Select(series => series.SeriesText!.Descendants<C.NumericValue>().Single().Text));
        Assert.Equal(Values(names.Length - 1, 10), CachedValues(stock.Elements<C.LineChartSeries>().Last()));
        Assert.Equal(names.Last(), WorkbookCell(part.EmbeddedPackagePart!, ColumnOf(names.Length - 1) + "1"));
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void StockChart_KeepsTheLineAndMarkerGivenToASeries() {
        OfficeChartData data = Data(new[] { "High", "Low", "Close" }, 0);
        OfficeColor red = OfficeColor.FromRgb(0xC0, 0x00, 0x00);
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Stock, new OfficeChartData(data.Categories, data.Series.Select((series, index) =>
            index == 2 ? series with { Color = red, MarkerShape = OfficeChartMarkerShape.Diamond } : series).ToArray()));

        using WordDocument reopened = Reload(document);
        AssertStyles(reopened);
        // New values alone leave the look alone.
        reopened.Charts.Single().UpdateData(Data(new[] { "High", "Low", "Close" }, 10));
        AssertStyles(reopened);

        static void AssertStyles(WordDocument source) {
            using WordprocessingDocument saved = WordPackageXml.OpenSaved(source);
            C.LineChartSeries[] series = saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.LineChartSeries>().ToArray();
            string[] lines = series.Select(item => item.ChartShapeProperties!.Descendants<DocumentFormat.OpenXml.Drawing.Outline>().Single().FirstChild!.LocalName).ToArray();
            Assert.Equal(new[] { "noFill", "noFill", "solidFill" }, lines);
            Assert.Equal(C.MarkerStyleValues.Diamond, series[2].Marker!.Symbol!.Val!.Value);
        }
    }

    [Fact]
    public void StockChart_UpdatesTheLineAndMarkerOfASeries() {
        OfficeColor red = OfficeColor.FromRgb(0xC0, 0x00, 0x00), blue = OfficeColor.FromRgb(0x00, 0x00, 0xC0);
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Stock, Close(series => series with { Color = red, MarkerShape = OfficeChartMarkerShape.Diamond }));

        C.LineChartSeries colored = Update(series => series with { Color = blue });
        Assert.Equal(C.MarkerStyleValues.Diamond, colored.Marker!.Symbol!.Val!.Value);
        Assert.Contains("0000C0", colored.Marker.OuterXml);
        Assert.DoesNotContain("C00000", colored.OuterXml);
        Assert.Equal("noFill", Update(series => series with { ShowMarkerOutline = false }).Marker!
            .Descendants<DocumentFormat.OpenXml.Drawing.Outline>().Single().FirstChild!.LocalName);
        Assert.Equal("noFill", MarkerOutline(Update(series => series)).FirstChild!.LocalName);
        Assert.Contains("0000C0", MarkerOutline(Update(series => series with { ShowMarkerOutline = true })).GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!.OuterXml);
        Assert.Equal("noFill", Update(series => series with { ConnectLine = false }).ChartShapeProperties!
            .Descendants<DocumentFormat.OpenXml.Drawing.Outline>().Single().FirstChild!.LocalName);
        Assert.Equal("noFill", Outline(Update(series => series)).FirstChild!.LocalName);
        Assert.Contains("0000C0", Outline(Update(series => series with { ConnectLine = true })).GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!.OuterXml);
        Assert.Equal(C.MarkerStyleValues.None, Update(series => series with { ShowMarkers = false }).Marker!.Symbol!.Val!.Value);
        Assert.Equal(C.MarkerStyleValues.Dash, Update(series => series with { ShowMarkers = true }).Marker!.Symbol!.Val!.Value);
        Assert.Empty(document.ValidateDocument());

        static DocumentFormat.OpenXml.Drawing.Outline Outline(C.LineChartSeries series) =>
            series.ChartShapeProperties!.GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()!;

        static DocumentFormat.OpenXml.Drawing.Outline MarkerOutline(C.LineChartSeries series) =>
            series.Marker!.ChartShapeProperties!.GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()!;

        C.LineChartSeries Update(Func<OfficeSeries, OfficeSeries> change) {
            document.Charts.Single().UpdateData(Close(change));
            using WordprocessingDocument saved = WordPackageXml.OpenSaved(document);
            return (C.LineChartSeries)saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.LineChartSeries>().Last().CloneNode(true);
        }

        static OfficeChartData Close(Func<OfficeSeries, OfficeSeries> change) {
            OfficeChartData data = Data(new[] { "High", "Low", "Close" }, 0);
            return new OfficeChartData(data.Categories, data.Series.Select((series, index) => index == 2 ? change(series) : series).ToArray());
        }
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    [InlineData(OfficeChartType.Radar)]
    [InlineData(OfficeChartType.Stock)]
    public void MarkerShapeNoneLeavesOutTheMarkersOfNewAndUpdatedSeries(OfficeChartType type) {
        using WordDocument document = WordDocument.Create();
        document.AddChart(type, Shaped(OfficeChartMarkerShape.None));
        Assert.All(Symbols(), symbol => Assert.Equal(C.MarkerStyleValues.None, symbol));

        document.Charts.Single().UpdateData(Shaped(OfficeChartMarkerShape.Diamond, show: true));
        Assert.All(Symbols(), symbol => Assert.Equal(C.MarkerStyleValues.Diamond, symbol));
        document.Charts.Single().UpdateData(Shaped(OfficeChartMarkerShape.None));
        Assert.All(Symbols(), symbol => Assert.Equal(C.MarkerStyleValues.None, symbol));

        C.MarkerStyleValues[] Symbols() {
            using WordprocessingDocument saved = WordPackageXml.OpenSaved(document);
            C.MarkerStyleValues[] symbols = saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.Symbol>().Select(symbol => symbol.Val!.Value).ToArray();
            Assert.Equal(3, symbols.Length);
            return symbols;
        }

        OfficeChartData Shaped(OfficeChartMarkerShape shape, bool show = false) {
            OfficeChartData data = Data(new[] { "High", "Low", "Close" }, 0);
            return new OfficeChartData(data.Categories, data.Series.Select((series, index) => {
                OfficeSeries styled = series with { MarkerShape = shape };
                if (type == OfficeChartType.Scatter) styled = styled with { XValues = series.Values.Select((_, point) => (double)point).ToArray() };
                return show ? styled with { ShowMarkers = true } : styled;
            }).ToArray());
        }
    }

    [Fact]
    public void LineChart_ShowsHiddenMarkersAgain() {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Line, Markers(true));

        Assert.Equal(C.MarkerStyleValues.None, Update(false));
        Assert.Equal(C.MarkerStyleValues.None, Update(null));
        Assert.Equal(C.MarkerStyleValues.Circle, Update(true));

        C.MarkerStyleValues Update(bool? visible) {
            document.Charts.Single().UpdateData(Markers(visible));
            using WordprocessingDocument saved = WordPackageXml.OpenSaved(document);
            return saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.LineChartSeries>().Single().Marker!.Symbol!.Val!.Value;
        }

        static OfficeChartData Markers(bool? visible) {
            OfficeChartData data = Data(new[] { "Sales" }, 0);
            return new OfficeChartData(data.Categories, data.Series.Select(series => visible is bool show ? series with { ShowMarkers = show } : series).ToArray());
        }
    }

    [Fact]
    public void ColumnChartWithoutALabelPositionLosesItsLabelsAsAContour() {
        string[] names = { "Low", "Mid", "High" };
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Column3DClustered, Data(names, 0));
        byte[] saved = document.ToBytes();
        var bytes = new MemoryStream();
        bytes.Write(saved, 0, saved.Length);
        using (WordprocessingDocument package = WordprocessingDocument.Open(bytes, true)) {
            foreach (C.TickLabelPosition position in package.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.TickLabelPosition>().ToArray()) position.Remove();
        }
        bytes.Position = 0;
        using WordDocument reopened = WordDocument.Load(bytes);
        OfficeChartData contour = Data(names, 10);
        reopened.Charts.Single().UpdateData(new OfficeChartData(contour.Categories,
            contour.Series.Select(series => series with { ChartType = OfficeChartType.SurfaceContour }).ToArray()));

        using WordprocessingDocument updated = WordPackageXml.OpenSaved(reopened);
        Assert.Equal(C.TickLabelPositionValues.None, updated.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.ValueAxis>().Single()
            .GetFirstChild<C.TickLabelPosition>()!.Val!.Value);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void ContourChart_UpdatedToAColumnChartDropsTheTopDownView() {
        string[] names = { "Low", "Mid", "High" };
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.SurfaceContour, Data(names, 0));
        using WordDocument reopened = Reload(document);
        OfficeChartData columns = Data(names, 10);
        reopened.Charts.Single().UpdateData(new OfficeChartData(columns.Categories,
            columns.Series.Select(series => series with { ChartType = OfficeChartType.Column3DClustered }).ToArray()));
        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        C.View3D view = saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.View3D>().Single();
        Assert.NotEqual((sbyte)90, view.RotateX!.Val!.Value);
        Assert.Equal(C.TickLabelPositionValues.NextTo, saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.ValueAxis>().Single()
            .GetFirstChild<C.TickLabelPosition>()!.Val!.Value);
    }

    [Fact]
    public void ColumnChartWithATopDownViewKeepsItWhenItsDataChanges() {
        string[] names = { "Low", "Mid", "High" };
        OfficeChartData columns = Data(names, 0);
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Column3DClustered, columns);
        byte[] saved = document.ToBytes();
        var bytes = new MemoryStream();
        bytes.Write(saved, 0, saved.Length);
        using (WordprocessingDocument package = WordprocessingDocument.Open(bytes, true)) {
            C.View3D authored = package.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.View3D>().Single();
            authored.RotateX = new C.RotateX { Val = 90 };
            authored.RotateY = new C.RotateY { Val = 0 };
            authored.Perspective = new C.Perspective { Val = 0 };
        }
        bytes.Position = 0;
        using WordDocument reopened = WordDocument.Load(bytes);
        reopened.Charts.Single().UpdateData(Data(names, 10));
        using WordprocessingDocument updated = WordPackageXml.OpenSaved(reopened);
        Assert.Equal((sbyte)90, updated.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.View3D>().Single().RotateX!.Val!.Value);
    }

    [Theory]
    [InlineData(OfficeChartType.Surface, false, false)]
    [InlineData(OfficeChartType.SurfaceWireframe, false, true)]
    [InlineData(OfficeChartType.SurfaceContour, true, false)]
    [InlineData(OfficeChartType.SurfaceContourWireframe, true, true)]
    public void SurfaceChart_WritesSurfaceGroupWithSeriesAxis(OfficeChartType kind, bool contour, bool wireframe) {
        string[] names = { "Low", "Mid", "High" };
        using WordDocument document = WordDocument.Create();
        document.AddChart(kind, Data(names, 0));

        using WordDocument reopened = Reload(document);
        reopened.Charts.Single().UpdateData(Data(names, 10));

        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        ChartPart part = saved.MainDocumentPart!.ChartParts.Single();
        C.PlotArea plot = part.ChartSpace!.Descendants<C.PlotArea>().Single();
        OpenXmlCompositeElement group = contour ? Assert.Single(plot.Elements<C.SurfaceChart>()) : Assert.Single(plot.Elements<C.Surface3DChart>());
        Assert.Equal(wireframe, group.GetFirstChild<C.Wireframe>()!.Val!.Value);
        Assert.Equal(3, group.Elements<C.AxisId>().Count());
        Assert.Single(plot.Elements<C.SeriesAxis>());
        Assert.Equal(Values(1, 10), CachedValues(group.Elements<C.SurfaceChartSeries>().ElementAt(1)));
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeChartType.Column3DClustered, "bar3DChart", "col", "clustered", 2)]
    [InlineData(OfficeChartType.Column3DStacked, "bar3DChart", "col", "stacked", 2)]
    [InlineData(OfficeChartType.Column3DStacked100, "bar3DChart", "col", "percentStacked", 2)]
    [InlineData(OfficeChartType.Bar3DClustered, "bar3DChart", "bar", "clustered", 2)]
    [InlineData(OfficeChartType.Bar3DStacked, "bar3DChart", "bar", "stacked", 2)]
    [InlineData(OfficeChartType.Bar3DStacked100, "bar3DChart", "bar", "percentStacked", 2)]
    [InlineData(OfficeChartType.Line3D, "line3DChart", null, "standard", 3)]
    [InlineData(OfficeChartType.Area3D, "area3DChart", null, "standard", 2)]
    [InlineData(OfficeChartType.Area3DStacked, "area3DChart", null, "stacked", 2)]
    [InlineData(OfficeChartType.Area3DStacked100, "area3DChart", null, "percentStacked", 2)]
    [InlineData(OfficeChartType.Pie3D, "pie3DChart", null, null, 0)]
    public void ThreeDimensionalChart_WritesItsGroupAndViewAndAcceptsNewData(OfficeChartType kind, string groupName,
        string? direction, string? grouping, int axisCount) {
        string[] names = kind == OfficeChartType.Pie3D ? new[] { "Share" } : new[] { "Low", "High" };
        using WordDocument document = WordDocument.Create();
        document.AddChart(kind, Data(names, 0), new WordChartOptions { Title = "Depth" });

        using WordDocument reopened = Reload(document);
        reopened.Charts.Single().UpdateData(Data(names, 10));

        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        C.Chart chart = saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.Chart>().Single();
        Assert.Single(chart.Elements<C.View3D>());
        OpenXmlElement group = chart.PlotArea!.ChildElements.Single(element => element.LocalName.EndsWith("Chart", StringComparison.Ordinal));
        Assert.Equal(groupName, group.LocalName);
        Assert.Equal(direction, Value(group, "barDir"));
        Assert.Equal(grouping, Value(group, "grouping"));
        Assert.Equal(axisCount, group.Elements<C.AxisId>().Count());
        Assert.Equal(axisCount, chart.PlotArea.ChildElements.Count(element => element.LocalName is "catAx" or "valAx" or "serAx"));
        Assert.Equal(names, group.ChildElements.Where(element => element.LocalName == "ser")
            .Select(series => series.Descendants<C.SeriesText>().Single().Descendants<C.NumericValue>().Single().Text));
        Assert.Equal(Values(0, 10), CachedValues(group.ChildElements.First(element => element.LocalName == "ser")));
        Assert.Empty(reopened.ValidateDocument());
        Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(saved));

        static string? Value(OpenXmlElement parent, string name) =>
            parent.ChildElements.SingleOrDefault(element => element.LocalName == name)?.GetAttribute("val", "").Value;
    }

    [Fact]
    public void ThreeDimensionalPie_KeepsSliceOffsetsWhenItsDataChanges() {
        using WordDocument document = WordDocument.Create();
        var series = new OfficeSeries("Share", Numbers(0, 0)) {
            PointExplosions = new[] { 20, 0, 0 }
        };
        document.AddChart(OfficeChartType.Pie3D, new OfficeChartData(Categories, new[] { series }));

        using WordDocument reopened = Reload(document);
        reopened.Charts.Single().UpdateData(Data(new[] { "Share" }, 10));

        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        C.PieChartSeries updated = saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.PieChartSeries>().Single();
        Assert.Contains(updated.Descendants<C.Explosion>(), explosion => explosion.Val?.Value == 20U);
        Assert.Equal(Values(0, 10), CachedValues(updated));
    }

    [Fact]
    public void ThreeDimensionalColumns_KeepShapeAndAxesWhenOfficeWroteAPlaceholderSeriesAxis() {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Column3DClustered, Data(new[] { "Low", "High" }, 0));
        using var stream = new MemoryStream();
        document.Save(stream);
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            C.Bar3DChart bars = package.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.Bar3DChart>().Single();
            bars.GetFirstChild<C.Shape>()!.Val = C.ShapeValues.Cylinder;
            bars.Elements<C.AxisId>().Last().InsertAfterSelf(new C.AxisId { Val = 0U });
        }
        stream.Position = 0;

        using WordDocument reopened = WordDocument.Load(stream);
        reopened.Charts.Single().UpdateData(Data(new[] { "Low", "High" }, 10));

        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        C.PlotArea plot = saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.PlotArea>().Single();
        C.Bar3DChart updated = plot.GetFirstChild<C.Bar3DChart>()!;
        Assert.Equal(C.ShapeValues.Cylinder, updated.GetFirstChild<C.Shape>()!.Val!.Value);
        Assert.Equal(new[] { plot.GetFirstChild<C.CategoryAxis>()!.AxisId!.Val!.Value, plot.GetFirstChild<C.ValueAxis>()!.AxisId!.Val!.Value },
            updated.Elements<C.AxisId>().Select(id => id.Val!.Value));
        Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(saved));
    }

    [Theory]
    [InlineData(OfficeChartType.Column3DClustered, true)]
    [InlineData(OfficeChartType.Bar3DStacked, false)]
    [InlineData(OfficeChartType.Area3D, true)]
    [InlineData(OfficeChartType.Line3D, true)]
    public void ThreeDimensionalChart_KeepsAnExistingSeriesAxisWhenItsDataChanges(OfficeChartType kind, bool crossesCategories) {
        using WordDocument document = WordDocument.Create();
        document.AddChart(kind, Data(new[] { "Low", "High" }, 0));
        using var stream = new MemoryStream();
        document.Save(stream);
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            C.PlotArea plot = package.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.PlotArea>().Single();
            plot.GetFirstChild<C.SeriesAxis>()?.Remove();
            OpenXmlElement group = plot.ChildElements.Single(element => element.LocalName.EndsWith("Chart", StringComparison.Ordinal));
            if (group.Elements<C.AxisId>().Count() == 3) group.Elements<C.AxisId>().Last().Remove();
            group.Elements<C.AxisId>().Last().InsertAfterSelf(new C.AxisId { Val = 77U });
            uint crossing = crossesCategories ? plot.GetFirstChild<C.CategoryAxis>()!.AxisId!.Val!.Value : plot.GetFirstChild<C.ValueAxis>()!.AxisId!.Val!.Value;
            plot.GetFirstChild<C.ValueAxis>()!.InsertAfterSelf(new C.SeriesAxis(
                new C.AxisId { Val = 77U }, new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }), new C.Delete { Val = false },
                new C.AxisPosition { Val = C.AxisPositionValues.Bottom },
                new C.Title(new C.ChartText(new C.RichText(new DocumentFormat.OpenXml.Drawing.BodyProperties(),
                    new DocumentFormat.OpenXml.Drawing.Paragraph(new DocumentFormat.OpenXml.Drawing.Run(new DocumentFormat.OpenXml.Drawing.Text("Regions")))))),
                new C.CrossingAxis { Val = crossing }));
        }
        stream.Position = 0;

        using WordDocument loaded = WordDocument.Load(stream);
        loaded.Charts.Single().UpdateData(Data(new[] { "Low", "High" }, 10));
        using WordDocument reopened = Reload(loaded);
        reopened.Charts.Single().UpdateData(Data(new[] { "Low", "High" }, 20));

        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        C.PlotArea updated = saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.PlotArea>().Single();
        C.SeriesAxis axis = Assert.Single(updated.Elements<C.SeriesAxis>());
        Assert.Equal("Regions", axis.GetFirstChild<C.Title>()!.InnerText);
        uint categoryId = updated.GetFirstChild<C.CategoryAxis>()!.AxisId!.Val!.Value;
        uint valueId = updated.GetFirstChild<C.ValueAxis>()!.AxisId!.Val!.Value;
        Assert.Equal(crossesCategories ? categoryId : valueId, axis.GetFirstChild<C.CrossingAxis>()!.Val!.Value);
        OpenXmlElement updatedGroup = updated.ChildElements.Single(element => element.LocalName.EndsWith("Chart", StringComparison.Ordinal));
        Assert.Equal(new[] { categoryId, valueId, axis.AxisId!.Val!.Value }, updatedGroup.Elements<C.AxisId>().Select(id => id.Val!.Value));
        Assert.Equal(Values(0, 20), CachedValues(updatedGroup.ChildElements.First(element => element.LocalName == "ser")));
        Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(saved));
    }

    [Fact]
    public void ChartExChart_RejectsRoundedCornersBeforeChangingTheDocument() {
        using WordDocument document = WordDocument.Create();
        int paragraphs = document.Paragraphs.Count;
        var options = new WordChartOptions { RoundedCorners = true };
        Assert.Throws<NotSupportedException>(() => document.AddChart(OfficeChartType.Funnel, Data(new[] { "Sales" }, 0), options));
        Assert.Equal(paragraphs, document.Paragraphs.Count);
        WordParagraph paragraph = document.AddParagraph("Anchor");
        Assert.Throws<NotSupportedException>(() => paragraph.AddChart(OfficeChartType.Funnel, Data(new[] { "Sales" }, 0), options));
        Assert.Empty(document.Charts);
    }

    [Theory]
    [InlineData(OfficeChartType.Funnel, "funnel", "cx2")]
    [InlineData(OfficeChartType.Waterfall, "waterfall", "cx1")]
    [InlineData(OfficeChartType.BoxWhisker, "boxWhisker", "cx1")]
    [InlineData(OfficeChartType.Treemap, "treemap", "cx1")]
    [InlineData(OfficeChartType.Sunburst, "sunburst", "cx1")]
    [InlineData(OfficeChartType.Histogram, "clusteredColumn", "cx1")]
    [InlineData(OfficeChartType.Pareto, "clusteredColumn", "cx1")]
    public void ChartExChart_WritesChartExPartWithEmbeddedWorkbookAndSurvivesReload(OfficeChartType kind, string layout, string requires) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(kind, Data(new[] { "Sales" }, 0),
            new WordChartOptions { Title = "Pipeline", Width = OfficeLength.Pixels(400), Height = OfficeLength.Pixels(300) });
        chart.AltText = "Sales pipeline";
        chart.UpdateData(Data(new[] { "Sales" }, 10));

        using WordDocument reopened = Reload(document);
        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        ExtendedChartPart part = saved.MainDocumentPart!.ExtendedChartParts.Single();
        Assert.Equal("application/vnd.ms-office.chartex+xml", part.ContentType);
        // Word refuses to open the document without them.
        Assert.Single(part.ChartStyleParts);
        Assert.Single(part.ChartColorStyleParts);
        Cx.ChartSpace space = part.ChartSpace!;
        var series = space.Descendants<Cx.Series>().ToList();
        Assert.Equal(layout, series[0].GetAttribute("layoutId", "").Value);
        Assert.Equal(kind == OfficeChartType.Pareto ? "paretoLine" : null,
            series.Skip(1).Select(item => item.GetAttribute("layoutId", "").Value).SingleOrDefault());
        Assert.Equal("Pipeline", space.Descendants<Cx.ChartTitle>().Single().InnerText);
        Cx.Data data = space.Descendants<Cx.Data>().Single();
        Assert.Equal(Values(0, 10), data.Descendants().Where(element => element.LocalName == "numDim")
            .Single().Descendants().Where(element => element.LocalName == "pt").Select(point => point.InnerText));
        // A histogram bins the values, so it has no category dimension.
        Assert.Equal(kind != OfficeChartType.Histogram, data.Descendants().Any(element => element.LocalName == "strDim"));

        string workbookId = space.Descendants<Cx.ExternalData>().Single().Id!.Value!;
        EmbeddedPackagePart workbook = Assert.IsType<EmbeddedPackagePart>(part.GetPartById(workbookId));
        Assert.Equal("13", WorkbookCell(workbook, "B4"));

        OpenXmlElement reference = saved.MainDocumentPart.Document!.Descendants()
            .Single(element => element.LocalName == "chart" && element.NamespaceUri == "http://schemas.microsoft.com/office/drawing/2014/chartex");
        Assert.Same(part, saved.MainDocumentPart.GetPartById(reference.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Value!));
        var choice = reference.Ancestors().First(element => element.LocalName == "Choice");
        Assert.Equal(requires, choice.GetAttribute("Requires", "").Value);
        Assert.Equal("Sales pipeline", choice.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>().Single().Description!.Value);
        // Office writes a Pareto axis reference as a val attribute and refuses element text, which is all the SDK schema allows.
        Assert.Empty(reopened.ValidateDocument().Where(error => error.NodeName != "axisId"));
        var writtenAxes = space.Descendants().Where(element => element.LocalName == "axis")
            .Select(element => element.GetAttribute("id", "").Value).ToList();
        Assert.All(space.Descendants<Cx.AxisId>(), axis => {
            string value = axis.GetAttribute("val", "").Value!;
            Assert.True(uint.TryParse(value, out _), value);
            Assert.Contains(value, writtenAxes);
            Assert.Empty(axis.InnerText);
        });
    }

    // Word stores a picture of the chart for older versions, which stays for the kinds that are not drawn.
    [Theory]
    [InlineData(OfficeChartType.Waterfall, true)]
    [InlineData(OfficeChartType.Waterfall, false)] // its values are not stored
    [InlineData(OfficeChartType.Funnel, true)]
    [InlineData(OfficeChartType.Pareto, true)]
    [InlineData(OfficeChartType.BoxWhisker, true)]
    [InlineData(OfficeChartType.Treemap, true)]
    [InlineData(OfficeChartType.BoxWhisker, false, 257)] // more series than PDF export draws
    public void ChartExChart_IsDrawnInsteadOfItsFallback(OfficeChartType kind, bool drawn, int series = 1) {
        using WordDocument document = WordDocument.Create();
        document.AddChart(kind, Data(Enumerable.Range(1, series).Select(number => "Sales " + number).ToArray(), 0));
        byte[] saved = PackageEntries.RewriteXml(document.ToBytes(), "word/document.xml", root =>
            root.Descendants().Single(element => element.Name.LocalName == "Fallback").Add(
                new System.Xml.Linq.XElement(root.Name.Namespace + "t", "Fallback")));
        if (!drawn && kind == OfficeChartType.Waterfall) saved = PackageEntries.RewriteXml(saved, "word/charts/chartEx1.xml", root =>
            root.Descendants().Single(element => element.Name.LocalName == "numDim").Elements().Single(element => element.Name.LocalName == "lvl").Remove());
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(reopened.ToPdf().ToBytes());
        string text = pdf.GetPage(1).Text;

        Assert.Equal(drawn, text.Contains("Tue"));
        Assert.Equal(!drawn, text.Contains("Fallback"));
        if (series == 1) Assert.Equal(drawn, reopened.Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot) && snapshot.ChartType == kind);
    }

    // The stored picture is closer to Word than a chart that leaves out or changes one of its settings.
    [Theory]
    [InlineData("unchanged", true)]
    [InlineData("nested categories", true)] // Office only shows the innermost names
    [InlineData("different connector lines", false)]
    [InlineData("a setting without a place", false)]
    [InlineData("raised title", false)]
    [InlineData("a font for East Asian names", false)]
    [InlineData("a font for East Asian names that the chart does not have", true)]
    public void ChartExWaterfall_KeepsItsFallbackWhenASettingWouldBeLost(string change, bool drawn) {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Waterfall, Data(new[] { "Sales", "Costs" }, 0));
        byte[] saved = PackageEntries.RewriteXml(document.ToBytes(), "word/document.xml", root =>
            root.Descendants().Single(element => element.Name.LocalName == "Fallback").Add(new System.Xml.Linq.XElement(root.Name.Namespace + "t", "Fallback")));
        saved = PackageEntries.RewriteXml(saved, "word/charts/chartEx1.xml", root => {
            System.Xml.Linq.XNamespace cx = root.Name.Namespace, a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            if (change == "nested categories") {
                System.Xml.Linq.XElement level = root.Descendants(cx + "strDim").First().Element(cx + "lvl")!;
                level.AddAfterSelf(new System.Xml.Linq.XElement(level));
            } else if (change == "different connector lines") {
                System.Xml.Linq.XElement series = root.Descendants(cx + "series").Last();
                series.Element(cx + "spPr")?.Remove();
                series.Element(cx + "tx")!.AddAfterSelf(new System.Xml.Linq.XElement(cx + "spPr", new System.Xml.Linq.XElement(a + "ln", new System.Xml.Linq.XAttribute("w", "38100"),
                    new System.Xml.Linq.XElement(a + "solidFill", new System.Xml.Linq.XElement(a + "srgbClr", new System.Xml.Linq.XAttribute("val", "C00000"))))));
            } else if (change == "a setting without a place") {
                root.Descendants(cx + "plotArea").Single().Add(new System.Xml.Linq.XElement(cx + "spPr"));
            } else if (change.StartsWith("a font for East Asian names", StringComparison.Ordinal)) {
                if (!drawn) foreach (System.Xml.Linq.XElement names in root.Descendants(cx + "strDim")) names.Descendants(cx + "pt").First().Value = "\u58F2\u4E0A";
                System.Xml.Linq.XElement axis = root.Descendants(cx + "axis").Single(element => element.Element(cx + "catScaling") != null);
                axis.Element(cx + "txPr")?.Remove();
                axis.Element(cx + "tickLabels")!.AddAfterSelf(new System.Xml.Linq.XElement(cx + "txPr", new System.Xml.Linq.XElement(a + "bodyPr"), new System.Xml.Linq.XElement(a + "p",
                    new System.Xml.Linq.XElement(a + "pPr", new System.Xml.Linq.XElement(a + "defRPr", new System.Xml.Linq.XElement(a + "ea", new System.Xml.Linq.XAttribute("typeface", "MS Mincho")))))));
            } else if (change == "raised title") {
                root.Element(cx + "chart")!.Element(cx + "title")?.Remove();
                root.Element(cx + "chart")!.AddFirst(new System.Xml.Linq.XElement(cx + "title", new System.Xml.Linq.XElement(cx + "tx", new System.Xml.Linq.XElement(cx + "rich",
                    new System.Xml.Linq.XElement(a + "bodyPr"), new System.Xml.Linq.XElement(a + "p",
                        new System.Xml.Linq.XElement(a + "pPr", new System.Xml.Linq.XElement(a + "defRPr", new System.Xml.Linq.XAttribute("baseline", "30000"))),
                        new System.Xml.Linq.XElement(a + "r", new System.Xml.Linq.XElement(a + "t", "Steps")))))));
            }
        });
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(reopened.ToPdf().ToBytes());

        Assert.Equal(!drawn, pdf.GetPage(1).Text.Contains("Fallback"));
    }

    // Compatibility markup inside a chart's own drawing is not where Office puts it, and must not be followed in a circle.
    [Fact]
    public void ChartExWaterfall_ReadsCompatibilityMarkupInsideItsDrawing() {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Waterfall, Data(new[] { "Sales" }, 0));
        byte[] saved = PackageEntries.RewriteXml(document.ToBytes(), "word/document.xml", root => {
            System.Xml.Linq.XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            System.Xml.Linq.XElement data = root.Descendants().Single(element => element.Name.LocalName == "graphicData");
            data.ReplaceWith(new System.Xml.Linq.XElement(mc + "AlternateContent",
                new System.Xml.Linq.XElement(mc + "Choice", new System.Xml.Linq.XAttribute("Requires", "cx1"), data), new System.Xml.Linq.XElement(mc + "Fallback")));
        });
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));

        Assert.NotEmpty(reopened.ToPdf().ToBytes());
    }

    // Series without values are left out, and the totals stay with the series they belong to.
    [Fact]
    public void ChartExWaterfall_KeepsTheTotalsOfASeriesAfterAnEmptyOne() {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Waterfall, Data(new[] { "Empty", "Sales" }, 0));
        byte[] saved = PackageEntries.RewriteXml(document.ToBytes(), "word/charts/chartEx1.xml", root => {
            System.Xml.Linq.XNamespace cx = root.Name.Namespace;
            System.Xml.Linq.XElement level = root.Descendants(cx + "numDim").First().Element(cx + "lvl")!;
            level.RemoveNodes();
            level.SetAttributeValue("ptCount", "0");
            System.Xml.Linq.XElement series = root.Descendants(cx + "series").Last();
            series.Element(cx + "layoutPr")?.Remove();
            series.Element(cx + "dataId")!.AddAfterSelf(new System.Xml.Linq.XElement(cx + "layoutPr", new System.Xml.Linq.XElement(cx + "subtotals",
                new System.Xml.Linq.XElement(cx + "idx", new System.Xml.Linq.XAttribute("val", "1")))));
        });
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));

        Assert.True(reopened.Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Sales", snapshot.Data.Series.Single().Name);
        OfficeChartWaterfall waterfall = snapshot.Layout.PlotDetails!.Waterfall!;
        Assert.False(waterfall.IsTotal(0, 0));
        Assert.True(waterfall.IsTotal(0, 1));

        reopened.Charts.Single().UpdateData(Data(new[] { "Sales" }, 10));
        Assert.True(reopened.Charts.Single().TryGetOfficeSnapshot(out snapshot));
        Assert.Equal(new[] { 1 }, snapshot.Data.Series.Single().Totals);
    }

    // PDF export draws no chart with this many values, so the picture stored with it stays.
    [Fact]
    public void ChartExChart_WithTooManyValuesForPdfKeepsItsFallback() {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Histogram, new OfficeChartData(Enumerable.Repeat("", 4097), new[] { new OfficeSeries("Marks", Enumerable.Range(0, 4097).Select(value => (double)value)) }));
        byte[] saved = PackageEntries.RewriteXml(document.ToBytes(), "word/document.xml", root =>
            root.Descendants().Single(element => element.Name.LocalName == "Fallback").Add(new System.Xml.Linq.XElement(root.Name.Namespace + "t", "Fallback")));
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(reopened.ToPdf().ToBytes());

        Assert.Contains("Fallback", pdf.GetPage(1).Text);
    }

    [Fact]
    public void ChartExWaterfall_KeepsItsTotalsWhenItsDataChanges() {
        static OfficeChartData Steps(int count, params int[]? totals) => new(new[] { "Start", "Costs", "End" }.Take(count),
            new[] { new OfficeSeries("Amount", new[] { 90D, -40D, 50D }.Take(count)) { Totals = totals } });
        using WordDocument created = WordDocument.Create();
        created.AddChart(OfficeChartType.Waterfall, Steps(3, 0, 2));
        using WordDocument document = WordDocument.Load(new MemoryStream(created.ToBytes()));
        WordChart chart = document.Charts.Single();
        IReadOnlyList<int>? Totals() => chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot) ? snapshot.Data.Series[0].Totals : null;

        chart.UpdateData(Steps(3, null));
        Assert.Equal(new[] { 0, 2 }, Totals());
        chart.UpdateData(Steps(2, null));
        chart.UpdateData(Steps(3, null)); // the last value came back as a change
        Assert.Equal(new[] { 0 }, Totals());
        chart.UpdateData(Steps(3));
        Assert.Empty(Totals()!);
    }

    // A title is drawn in one format, so a waterfall whose title mixes several keeps the stored picture.
    [Theory]
    [InlineData("0", true)]
    [InlineData("1", false)]
    public void ChartExWaterfall_IsDrawnOnlyWhenItsTitleHasOneFormat(string secondRunBold, bool drawn) {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Waterfall, Data(new[] { "Sales" }, 0), new WordChartOptions { Title = "Steps" });
        byte[] saved = PackageEntries.RewriteXml(document.ToBytes(), "word/charts/chartEx1.xml", root => {
            System.Xml.Linq.XNamespace cx = root.Name.Namespace, a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            System.Xml.Linq.XElement Run(string text, string bold) => new(a + "r",
                new System.Xml.Linq.XElement(a + "rPr", new System.Xml.Linq.XAttribute("sz", "1800"), new System.Xml.Linq.XAttribute("b", bold), new System.Xml.Linq.XAttribute("cap", "none")),
                new System.Xml.Linq.XElement(a + "t", text));
            root.Descendants(cx + "title").First().Element(cx + "tx")!.ReplaceNodes(new System.Xml.Linq.XElement(cx + "rich", new System.Xml.Linq.XElement(a + "bodyPr"),
                new System.Xml.Linq.XElement(a + "p", new System.Xml.Linq.XElement(a + "pPr", new System.Xml.Linq.XAttribute("algn", "ctr"), new System.Xml.Linq.XElement(a + "defRPr")),
                    Run("Profit ", "0"), Run("bridge", secondRunBold))));
        });
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));

        Assert.Equal(drawn, reopened.Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        if (!drawn) return;
        Assert.Equal("Profit bridge", snapshot.Title);
        Assert.Equal(18D, snapshot.Style.TitleFontSize.ToPoints());
    }

    [Fact]
    public void ChartExChart_KeepsSeriesColorsAndRejectsAnUnwritableTitleBeforeChanging() {
        using WordDocument document = WordDocument.Create();
        var colored = new OfficeChartData(Categories, new[] {
            new OfficeSeries("Sales", Numbers(0, 0)) { Color = OfficeColor.FromRgb(0x2E, 0x8B, 0x57) }
        });
        Assert.Throws<ArgumentException>(() => document.AddChart(OfficeChartType.Funnel, colored,
            new WordChartOptions { Title = "Bad\u0001title" }));
        Assert.Empty(document.Paragraphs);

        document.AddChart(OfficeChartType.Funnel, colored);
        using WordDocument reopened = Reload(document);
        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        ExtendedChartPart part = Assert.Single(saved.MainDocumentPart!.ExtendedChartParts);
        OpenXmlElement fill = part.ChartSpace!.Descendants<Cx.Series>().Single().Descendants()
            .Single(element => element.LocalName == "srgbClr");
        Assert.Equal("2E8B57", fill.GetAttribute("val", "").Value);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void ChartExCharts_AreListedAfterReloadAndAcceptNewData() {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Funnel, Data(new[] { "Sales" }, 0));
        document.AddChart(OfficeChartType.Treemap, Data(new[] { "Sales" }, 0));

        using WordDocument loaded = Reload(document);
        Assert.Equal(2, loaded.Charts.Count);
        Assert.Equal(2, loaded.AllCharts.Count);
        WordChart funnel = loaded.Charts[0];
        WordChart treemap = loaded.Charts[1];
        funnel.UpdateData(Data(new[] { "Sales" }, 20));
        treemap.UpdateData(Data(new[] { "Sales" }, 30));
        funnel.Name = "Funnel";
        treemap.AltText = "Regional treemap";

        using WordDocument reopened = Reload(loaded);
        Assert.Equal("Funnel", reopened.Charts[0].Name);
        Assert.Equal("Regional treemap", reopened.Charts[1].AltText);
        using WordprocessingDocument saved = WordPackageXml.OpenSaved(reopened);
        var dataPoints = saved.MainDocumentPart!.ExtendedChartParts
            .Select(part => part.ChartSpace!.Descendants().Single(element => element.LocalName == "numDim")
                .Descendants().Where(element => element.LocalName == "pt").Select(point => point.InnerText).ToArray())
            .ToList();
        Assert.Contains(Values(0, 20), dataPoints);
        Assert.Contains(Values(0, 30), dataPoints);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ChartExChart_KeepsItsTitleTextWhenTakingNewData(bool linkedToCell) {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Funnel, Data(new[] { "Sales" }, 0), new WordChartOptions { Title = "Sales" });
        byte[] created = document.ToBytes();
        var stream = new MemoryStream();
        stream.Write(created, 0, created.Length);
        if (linkedToCell) {
            using WordprocessingDocument package = WordprocessingDocument.Open(stream, true);
            ExtendedChartPart part = package.MainDocumentPart!.ExtendedChartParts.Single();
            string xml;
            using (var reader = new StreamReader(part.GetStream())) xml = reader.ReadToEnd();
            string linked = xml.Replace("<cx:v>Sales</cx:v></cx:txData></cx:tx></cx:title>",
                "<cx:f>Sheet1!$B$1</cx:f><cx:v>Sales</cx:v></cx:txData></cx:tx></cx:title>");
            Assert.NotEqual(xml, linked);
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write(linked);
        }
        stream.Position = 0;

        using WordDocument loaded = WordDocument.Load(stream);
        loaded.Charts.Single().UpdateData(Data(new[] { "Sales" }, 20));

        using WordprocessingDocument saved = WordPackageXml.OpenSaved(loaded);
        OpenXmlElement title = saved.MainDocumentPart!.ExtendedChartParts.Single().ChartSpace!.Descendants()
            .Single(element => element.LocalName == "title");
        Assert.Equal("Sales", title.Descendants().Single(element => element.LocalName == "v").InnerText);
    }

    [Fact]
    public void ChartExChart_RejectsNewDataWhenAFormulaTitleHasNoCachedText() {
        using WordDocument document = WordDocument.Create();
        document.AddChart(OfficeChartType.Funnel, Data(new[] { "Sales" }, 0), new WordChartOptions { Title = "Sales" });
        byte[] created = document.ToBytes();
        var stream = new MemoryStream();
        stream.Write(created, 0, created.Length);
        string linked;
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            ExtendedChartPart part = package.MainDocumentPart!.ExtendedChartParts.Single();
            string xml;
            using (var reader = new StreamReader(part.GetStream())) xml = reader.ReadToEnd();
            linked = xml.Replace("<cx:v>Sales</cx:v></cx:txData></cx:tx></cx:title>", "<cx:f>Sheet1!$B$1</cx:f></cx:txData></cx:tx></cx:title>");
            Assert.NotEqual(xml, linked);
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write(linked);
        }
        stream.Position = 0;

        using WordDocument loaded = WordDocument.Load(stream);
        byte[] before = loaded.ToBytes();
        Assert.Throws<NotSupportedException>(() => loaded.Charts.Single().UpdateData(Data(new[] { "Sales" }, 20)));

        using WordprocessingDocument saved = WordPackageXml.OpenSaved(loaded);
        using var original = WordprocessingDocument.Open(new MemoryStream(before), false);
        ExtendedChartPart chart = saved.MainDocumentPart!.ExtendedChartParts.Single();
        ExtendedChartPart originalChart = original.MainDocumentPart!.ExtendedChartParts.Single();
        Assert.Equal(originalChart.ChartSpace!.OuterXml, chart.ChartSpace!.OuterXml);
        Assert.Equal(PartBytes(originalChart.EmbeddedPackagePart!), PartBytes(chart.EmbeddedPackagePart!));
    }

    private static byte[] PartBytes(OpenXmlPart part) {
        using Stream source = part.GetStream();
        using var copy = new MemoryStream();
        source.CopyTo(copy);
        return copy.ToArray();
    }

    [Fact]
    public void ChartExChart_RejectsCombinationsBeforeChangingTheDocument() {
        using WordDocument document = WordDocument.Create();
        var data = new OfficeChartData(Categories, new[] {
            new OfficeSeries("Sales", Numbers(0, 0)),
            new OfficeSeries("Plan", Numbers(1, 0)) { ShowMarkers = true, ChartType = OfficeChartType.Line }
        });

        Assert.Throws<NotSupportedException>(() => document.AddChart(OfficeChartType.Waterfall, data));

        Assert.Empty(document.Paragraphs);
        using WordprocessingDocument saved = WordPackageXml.OpenSaved(document);
        Assert.Empty(saved.MainDocumentPart!.ExtendedChartParts);
    }

    private static WordDocument Reload(WordDocument document) {
        var bytes = new MemoryStream(document.ToBytes());
        return WordDocument.Load(bytes);
    }

    private static OfficeChartData Data(IReadOnlyList<string> names, int offset) =>
        new(Categories, names.Select((name, index) => new OfficeSeries(name, Numbers(index, offset))).ToArray());

    // Each series has distinct values, so a value read from the wrong series fails.
    private static string[] Values(int series, int offset) =>
        Enumerable.Range(1, 3).Select(point => (series * 3 + point + offset).ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray();

    private static double[] Numbers(int series, int offset) => Values(series, offset).Select(double.Parse).ToArray();

    private static IEnumerable<string> CachedValues(OpenXmlElement series) =>
        series.GetFirstChild<C.Values>()!.Descendants<C.NumericPoint>().Select(point => point.NumericValue!.Text);

    private static string ColumnOf(int series) => ((char)('B' + series)).ToString();

    private static string WorkbookCell(EmbeddedPackagePart part, string reference) {
        using Stream stream = part.GetStream();
        using SpreadsheetDocument workbook = SpreadsheetDocument.Open(stream, false);
        S.Cell cell = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<S.Cell>()
            .Single(item => item.CellReference!.Value == reference);
        if (cell.DataType?.Value != S.CellValues.SharedString) return cell.CellValue!.Text;
        return workbook.WorkbookPart.SharedStringTablePart!.SharedStringTable!.Elements<S.SharedStringItem>()
            .ElementAt(int.Parse(cell.CellValue!.Text)).InnerText;
    }
}
