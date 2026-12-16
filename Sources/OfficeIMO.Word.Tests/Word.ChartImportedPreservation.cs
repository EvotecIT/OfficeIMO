using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartImportedPreservationTests {
    [Fact]
    public void SharedUpdateKeepsNewAreaBehindRetainedLine() {
        using var document = WordDocument.Create();
        var categories = new[] { "A", "B" };
        WordChart chart = document.AddChart(OfficeChartType.Line,            new OfficeChartData(categories, new[] {
                new OfficeSeries("Trend", new[] { 3d, 4d })
            }));
        chart.UpdateData(new OfficeChartData(categories, new[] {
            new OfficeSeries("Fill", new[] { 2d, 3d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Area
            },
            new OfficeSeries("Trend", new[] { 5d, 6d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line
            }
        }));
        C.PlotArea plot = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!;
        Assert.Equal(new[] { "areaChart", "lineChart" }, plot.ChildElements
            .Where(element => element.LocalName.EndsWith("Chart", StringComparison.Ordinal))
            .Select(element => element.LocalName));
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedUpdate_ReversedCategoryReferencesPreserveAxisFormatting() {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) });
        var chart = document.AddChart(OfficeChartType.Line,data);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var ids = plot.GetFirstChild<C.LineChart>()!.Elements<C.AxisId>().ToArray();
            uint first = ids[0].Val!.Value; ids[0].Val = ids[1].Val; ids[1].Val = first;
            var imported = plot.GetFirstChild<C.ValueAxis>()!;
            imported.AddChild(Title("Imported scale"), true);
            imported.Scaling!.AddChild(new C.MaxAxisValue { Val = 123 }, true);
        });
        Assert.Empty(document.ValidateDocument());
        chart.UpdateData(data);
        var value = WordChartXml.Read(chart).Descendants<C.ValueAxis>().Single();
        Assert.Equal("Imported scale", value.GetFirstChild<C.Title>()!.InnerText);
        Assert.Equal(123d, value.Scaling!.GetFirstChild<C.MaxAxisValue>()!.Val!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SharedUpdate_PreservesSingleCategoryLayerWithRepositionedPrimaryValueAxis(bool top) {
        var position = top ? C.AxisPositionValues.Top : C.AxisPositionValues.Right;
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) });
        var chart = document.AddChart(OfficeChartType.Line,data);
        WordChartXml.Edit(document, chart, space => {
            var edited = space.GetFirstChild<C.Chart>()!.PlotArea!;
            edited.GetFirstChild<C.LineChart>()!.AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
            edited.GetFirstChild<C.ValueAxis>()!.AxisPosition!.Val = position;
        });
        chart.UpdateData(data);
        var plot = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!;
        Assert.True(plot.GetFirstChild<C.LineChart>()!.GetFirstChild<C.DataLabels>()?.GetFirstChild<C.ShowValue>()?.Val?.Value);
        Assert.Equal(position, plot.GetFirstChild<C.ValueAxis>()!.AxisPosition!.Val!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SharedUpdate_RejectsScatterLayersWithDifferentAxisPairsBeforeMutation(bool cacheOnly) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("First", new[] { 1d, 2d }) { XValues = new[] { 1d, 2d } }, new OfficeSeries("Second", new[] { 3d, 4d }) { XValues = new[] { 1d, 2d } } });
        var chart = document.AddChart(OfficeChartType.Scatter,data);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var first = plot.GetFirstChild<C.ScatterChart>()!;
            var second = (C.ScatterChart)first.CloneNode(true);
            first.Elements<C.ScatterChartSeries>().Last().Remove(); second.Elements<C.ScatterChartSeries>().First().Remove();
            var horizontal = (C.ValueAxis)plot.Elements<C.ValueAxis>().First().CloneNode(true);
            var vertical = (C.ValueAxis)plot.Elements<C.ValueAxis>().Last().CloneNode(true);
            horizontal.AxisId!.Val = 400001; horizontal.CrossingAxis!.Val = 400002;
            vertical.AxisId!.Val = 400002; vertical.CrossingAxis!.Val = 400001;
            second.Elements<C.AxisId>().First().Val = 400001; second.Elements<C.AxisId>().Last().Val = 400002;
            plot.InsertAfter(second, first); plot.Append(horizontal, vertical);
        });
        if (cacheOnly) DropEmbeddedWorkbook(document, chart);
        Assert.Empty(document.ValidateDocument());
        string before = WordChartXml.Read(chart).OuterXml;
        byte[] Workbook() => cacheOnly ? Array.Empty<byte>() : EmbeddedWorkbooks(document, chart).Single().ReadBytes();
        byte[] workbookBefore = Workbook();
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(data));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        Assert.Equal(workbookBefore, Workbook());
        if (cacheOnly) Assert.Empty(EmbeddedWorkbooks(document, chart));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SharedUpdate_RejectsRepeatedLayersWithDifferentAxisPairsBeforeMutation(bool cacheOnly) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("First", new[] { 1d, 2d }), new OfficeSeries("Second", new[] { 3d, 4d }) });
        var chart = document.AddChart(OfficeChartType.Line,data);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var first = plot.GetFirstChild<C.LineChart>()!;
            var second = (C.LineChart)first.CloneNode(true);
            first.Elements<C.LineChartSeries>().Last().Remove(); second.Elements<C.LineChartSeries>().First().Remove();
            var category = (C.CategoryAxis)plot.Elements<C.CategoryAxis>().Single().CloneNode(true);
            var value = (C.ValueAxis)plot.Elements<C.ValueAxis>().Single().CloneNode(true);
            category.AxisId!.Val = 400001; category.CrossingAxis!.Val = 400002;
            value.AxisId!.Val = 400002; value.CrossingAxis!.Val = 400001;
            second.Elements<C.AxisId>().First().Val = 400001; second.Elements<C.AxisId>().Last().Val = 400002;
            plot.InsertAfter(second, first); plot.Append(category, value);
        });
        if (cacheOnly) DropEmbeddedWorkbook(document, chart);
        Assert.Empty(document.ValidateDocument());
        string before = WordChartXml.Read(chart).OuterXml;
        byte[] Workbook() => cacheOnly ? Array.Empty<byte>() : EmbeddedWorkbooks(document, chart).Single().ReadBytes();
        byte[] workbookBefore = Workbook();
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(data));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        Assert.Equal(workbookBefore, Workbook());
        if (cacheOnly) Assert.Empty(EmbeddedWorkbooks(document, chart));
    }

    [Fact]
    public void SharedUpdate_PreservesBubbleLayerAndReferencedTopRightAxes() {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { OfficeSeries.CreateBubble("Bubbles", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 5d, 6d }) });
        var chart = document.AddChart(OfficeChartType.Bubble,data);
        WordChartXml.Edit(document, chart, space => {
            var edited = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var bubble = edited.GetFirstChild<C.BubbleChart>()!;
            bubble.GetFirstChild<C.BubbleScale>()!.Val = 150;
            foreach (var axis in edited.Elements<C.ValueAxis>()) axis.AxisPosition!.Val = axis.AxisPosition.Val!.Value == C.AxisPositionValues.Bottom ? C.AxisPositionValues.Top : C.AxisPositionValues.Right;
        });
        Assert.Empty(document.ValidateDocument());
        chart.UpdateData(data);
        var plot = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!;
        Assert.Equal(150, (int)plot.GetFirstChild<C.BubbleChart>()!.GetFirstChild<C.BubbleScale>()!.Val!.Value);
        Assert.Contains(plot.Elements<C.ValueAxis>(), axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Top);
        Assert.Contains(plot.Elements<C.ValueAxis>(), axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    public void SharedUpdate_ShrinkingUnevenLayersRetainsSeriesInTheirOriginalLayer(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "1", "2" }, Enumerable.Range(0, 4).Select(index =>
            new OfficeSeries("Series " + index, new[] { index + 1d, index + 2d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null
            }));
        var chart = document.AddChart(kind,data);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var first = (DocumentFormat.OpenXml.OpenXmlCompositeElement)plot.ChildElements.Single(element => element.LocalName.EndsWith("Chart", StringComparison.Ordinal));
            var second = (DocumentFormat.OpenXml.OpenXmlCompositeElement)first.CloneNode(true);
            var firstSeries = first.ChildElements.Where(element => element.LocalName == "ser").ToArray();
            firstSeries.Last().Remove();
            foreach (var item in second.ChildElements.Where(element => element.LocalName == "ser").Take(3).ToList()) item.Remove();
            ((DocumentFormat.OpenXml.OpenXmlCompositeElement)firstSeries[1]).AddChild(new C.DataLabels(new C.ShowSeriesName { Val = true }), true);
            first.AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
            second.AddChild(new C.DataLabels(new C.ShowValue { Val = false }), true);
            plot.InsertAfter(second, first);
        });
        Assert.Empty(document.ValidateDocument());
        chart.UpdateData(new OfficeChartData(data.Categories, data.Series.Take(2)));
        var layers = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!.ChildElements.Where(element => element.LocalName.EndsWith("Chart", StringComparison.Ordinal)).ToArray();
        Assert.Equal(2, layers.Length);
        Assert.Single(layers[0].ChildElements, element => element.LocalName == "ser");
        Assert.Single(layers[1].ChildElements, element => element.LocalName == "ser");
        Assert.True(layers[0].GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
        Assert.False(layers[1].GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedUpdate_PreservesAxesByTheirChartReferencesWhenXmlOrderChanges() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,Combo());
        WordChartXml.Edit(document, chart, space => {
            var edited = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var primary = edited.Elements<C.ValueAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Left);
            var right = edited.Elements<C.ValueAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            primary.AddChild(Title("Primary"), true); right.AddChild(Title("Secondary"), true);
            primary.Scaling!.AddChild(new C.MaxAxisValue { Val = 10 }, true);
            right.Scaling!.AddChild(new C.MaxAxisValue { Val = 100 }, true);
            right.Remove(); edited.InsertBefore(right, primary);
            var categories = edited.Elements<C.CategoryAxis>().ToArray();
            categories[1].Remove(); edited.InsertBefore(categories[1], categories[0]);
        });
        Assert.Empty(document.ValidateDocument());
        chart.UpdateData(Combo());
        var plot = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!;
        uint secondaryId = plot.GetFirstChild<C.LineChart>()!.Elements<C.AxisId>().Last().Val!.Value;
        var secondary = plot.Elements<C.ValueAxis>().Single(axis => axis.AxisId!.Val!.Value == secondaryId);
        Assert.Equal("Secondary", secondary.GetFirstChild<C.Title>()!.InnerText);
        Assert.Equal(100d, secondary.Scaling!.GetFirstChild<C.MaxAxisValue>()!.Val!.Value);
        Assert.Equal(C.AxisPositionValues.Right, secondary.AxisPosition!.Val!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedUpdate_PreservesSecondaryLayerWhenItsCategoryAxisIsVisible() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,Combo());
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            plot.Elements<C.CategoryAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Top).Delete!.Val = false;
            plot.GetFirstChild<C.LineChart>()!.AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
        });
        chart.UpdateData(Combo());
        Assert.True(WordChartXml.Read(chart).Descendants<C.LineChart>().Single().GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void SharedUpdate_PreservesSeparateNativeLayersSharingFamilyAndAxes(int updatedSeriesCount) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("First", new[] { 1d, 2d }), new OfficeSeries("Second", new[] { 3d, 4d }) });
        var chart = document.AddChart(OfficeChartType.Line,data);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var first = plot.GetFirstChild<C.LineChart>()!;
            var second = (C.LineChart)first.CloneNode(true);
            first.Elements<C.LineChartSeries>().Last().Remove(); second.Elements<C.LineChartSeries>().First().Remove();
            first.AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
            second.AddChild(new C.DataLabels(new C.ShowValue { Val = false }), true);
            plot.InsertAfter(second, first);
        });
        Assert.Empty(document.ValidateDocument());
        var updated = new OfficeChartData(data.Categories, Enumerable.Range(0, updatedSeriesCount).Select(index =>
            new OfficeSeries(index == 1 ? "Second" : "Series " + index, new[] { index + 10d, index + 20d })));
        chart.UpdateData(updated);
        var layers = WordChartXml.Read(chart).Descendants<C.LineChart>().ToArray();
        Assert.Equal(Math.Min(2, updatedSeriesCount), layers.Length);
        Assert.True(layers[0].GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
        if (updatedSeriesCount > 1) {
            Assert.False(layers[1].GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
            Assert.Equal("Second", layers[1].Descendants<C.SeriesText>().First().Descendants<C.StringPoint>().Single().NumericValue!.Text);
        }
        Assert.Equal(updatedSeriesCount, layers.Sum(layer => layer.Elements<C.LineChartSeries>().Count()));
        Assert.Empty(document.ValidateDocument());
        using var bytes = new System.IO.MemoryStream(); document.Save(bytes); bytes.Position = 0;
        using var reopened = WordDocument.Load(bytes);
        Assert.Equal(layers.Length, WordChartXml.Read(reopened.Charts.Single()).Descendants<C.LineChart>().Count());
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData("standard")]
    [InlineData("filled")]
    public void SharedUpdate_PreservesImportedRadarStyle(string style) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Series", new[] { 1d, 2d }) });
        var chart = document.AddChart(OfficeChartType.Radar,data);
        WordChartXml.Edit(document, chart, space =>
            space.Descendants<C.RadarStyle>().Single().Val = style == "filled" ? C.RadarStyleValues.Filled : C.RadarStyleValues.Standard);
        chart.UpdateData(data);
        Assert.Equal(style, WordChartXml.Read(chart).Descendants<C.RadarStyle>().Single().Val!.InnerText);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedUpdate_RejectsAnExternallyLinkedWorkbookBeforeChangingNativeData() {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Series", new[] { 1d, 2d }) });
        var chart = document.AddChart(OfficeChartType.Line,data);
        WordPackageXml.DeletePart(document, EmbeddedWorkbooks(document, chart).Single());
        string link = WordChartXml.Part(document, chart).AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/package", "https://example.test/data.xlsx");
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.ExternalData>()!.Id = link);
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(data));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        Assert.Empty(EmbeddedWorkbooks(document, chart));
        Assert.Equal(link, WordChartXml.Read(chart).GetFirstChild<C.ExternalData>()!.Id!.Value);
    }

    [Fact]
    public void SharedUpdate_PreservesFormattedLegendEntriesWhileUpdatingDeletion() {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Series", new[] { 1d, 2d }) });
        var chart = document.AddChart(OfficeChartType.Line,data);
        var text = new C.TextProperties(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties { FontSize = 1800 })));
        WordChartXml.Edit(document, chart, space =>
            space.Descendants<C.Legend>().Single().AddChild(new C.LegendEntry(new C.Index { Val = 0 }, text), true));
        Assert.Empty(document.ValidateDocument());
        chart.UpdateData(data);
        var entry = WordChartXml.Read(chart).Descendants<C.LegendEntry>().Single();
        Assert.Equal(text.OuterXml, entry.GetFirstChild<C.TextProperties>()!.OuterXml);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeChartType.Pie, OfficeChartType.Line)]
    [InlineData(OfficeChartType.Line, OfficeChartType.Pie)]
    public void SharedUpdate_DropsFormattedLegendEntriesWhenIndexMeaningChanges(
        OfficeChartType originalKind, OfficeChartType updatedKind) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Series", new[] { 1d, 2d }) });
        WordChart chart = document.AddChart(originalKind,data);
        var text = new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
            new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties { FontSize = 1800 })));
        WordChartXml.Edit(document, chart, space =>
            space.Descendants<C.Legend>().Single().AddChild(new C.LegendEntry(new C.Index { Val = 0 }, text), true));

        // The chart keeps its type; the series render kind changes what a legend index refers to.
        chart.UpdateData(new OfficeChartData(data.Categories, new[] {
            new OfficeSeries("Series", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = updatedKind }
        }));

        Assert.DoesNotContain(WordChartXml.Read(chart).Descendants<C.LegendEntry>(),
            entry => entry.GetFirstChild<C.TextProperties>() != null);
        Assert.Empty(document.ValidateDocument());
    }

    private static C.Title Title(string value) => new C.Title(new C.ChartText(new C.RichText(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.Run(new A.Text(value))))));
    private static OfficeChartData Combo() => new OfficeChartData(new[] { "A", "B" }, new[] {
        new OfficeSeries("Counts", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = OfficeChartType.ColumnClustered },
        new OfficeSeries("Rates", new[] { 10d, 20d }) {
            ShowMarkers = true,
            ChartType = OfficeChartType.Line,
            AxisGroup = OfficeChartAxisGroup.Secondary
        } });

    private static IReadOnlyList<WordPartView> EmbeddedWorkbooks(WordDocument document, WordChart chart) =>
        WordChartXml.Part(document, chart).Parts(OfficeOpcRelationshipTypes.Package).ToList();

    private static void DropEmbeddedWorkbook(WordDocument document, WordChart chart) {
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.ExternalData>()!.Remove());
        WordPackageXml.DeletePart(document, EmbeddedWorkbooks(document, chart).Single());
    }
}
