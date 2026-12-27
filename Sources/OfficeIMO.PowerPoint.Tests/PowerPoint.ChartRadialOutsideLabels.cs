using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartRadialOutsideLabelsTests {
    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void LongOutsideLabelsTakeSeveralLinesInsteadOfBeingShortened(OfficeChartType kind) {
        using var presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(kind,
            new OfficeChartData(new[] { "A category name that is far too long for the room beside the slices, " + new string('x', 200), "B" },
                new[] { new OfficeSeries("Status", new[] { 3d, 4d }) }));
        chart.DataLabels(showValue: false, showCategoryName: true)
            .DataLabelPosition(OfficeChartDataLabelPosition.OutsideEnd);

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot, null, diagnostics);
        string[] texts = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        // The legend names the slice in one line.
        string label = string.Concat(texts.TakeWhile(text => text != "B")).Replace(" ", string.Empty);
        Assert.Equal(snapshot.Data.Categories[0].Replace(" ", string.Empty), label);
        Assert.Contains(snapshot.Data.Categories[0], texts);
        Assert.Empty(diagnostics);
    }

    [Fact]
    public void AuthoredEmptyLeaderLinesContainerProjectsOutsideLabels() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        PowerPointChart chart = slide.AddChart(OfficeChartType.Pie,
            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 3d, 4d })
            }));
        chart.DataLabels(showValue: false, showCategoryName: true)
            .DataLabelPosition(OfficeChartDataLabelPosition.OutsideEnd)
            .DataLabelLeaderLines(true);
        C.DataLabels labels = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.PieChart>()
            .Single().GetFirstChild<C.DataLabels>()!;
        Assert.Empty(labels.GetFirstChild<C.LeaderLines>()!.ChildElements);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.True(snapshot.Layout.ShowDataLabelLeaderLines);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeOutsideLabelsRetainLeaderLineSetting(bool showLeaderLines) {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.Doughnut,
            new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Status", new[] { 3d, 4d, 5d })
            }));
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.DoughnutChart native = markup
            .Descendants<C.DoughnutChart>().Single();
        var labels = new C.DataLabels();
        labels.AddChild(new C.DataLabelPosition { Val = C.DataLabelPositionValues.OutsideEnd }, true);
        labels.AddChild(new C.ShowCategoryName { Val = true }, true);
        labels.AddChild(new C.ShowLeaderLines { Val = showLeaderLines }, true);
        native.AddChild(labels, true);

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(OfficeChartDataLabelPosition.OutsideEnd, snapshot.Layout.DataLabelPosition);
        Assert.Equal(showLeaderLines, snapshot.Layout.ShowDataLabelLeaderLines);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
        // The labels of a ring stand on it, so no line leads to them.
        Assert.Equal(0, drawing.Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Line));
        foreach (string category in new[] { "A", "B", "C" })
            Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text.Contains(category));
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void NativeOutsideLabelsUseChartDefaultFontSize() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.Doughnut,
            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 3d, 4d })
            }));
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.ChartSpace space = markup;
        space.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
            new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties { FontSize = 1800 }))), true);
        C.DoughnutChart native = space.Descendants<C.DoughnutChart>().Single();
        var labels = new C.DataLabels();
        labels.AddChild(new C.DataLabelPosition { Val = C.DataLabelPositionValues.OutsideEnd }, true);
        labels.AddChild(new C.ShowCategoryName { Val = true }, true);
        native.AddChild(labels, true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(18D, snapshot.Layout.DataLabelFontSize.ToPoints());
    }

    [Fact]
    public void NativeDataLabelsPreserveExplicitTypeface() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 3d, 4d })
            }));
        chart.DataLabels(showValue: true);
        PowerPointPackageFixture.RemoveChartStyles(chart);
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.DataLabels labels = markup
            .Descendants<C.BarChart>().Single().GetFirstChild<C.DataLabels>()!;
        labels.GetFirstChild<C.TextProperties>()?.Remove();
        labels.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
            new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(
                new A.LatinFont { Typeface = "Georgia" })))), true);
        Assert.Contains("Georgia", labels.OuterXml);
        Assert.Equal("Georgia", labels.GetFirstChild<C.TextProperties>()?
            .Descendants<A.LatinFont>().Single().Typeface?.Value);

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Georgia", snapshot.Layout.DataLabelFontFamily);
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>(),
            text => text.Font.FamilyName == "Georgia");
    }

    [Fact]
    public void DataUpdatePreservesGroupPointLabels() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Status", new[] { 3d, 4d })
        });
        PowerPointChart chart = slide.AddChart(OfficeChartType.Pie, data);
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.PieChart native = markup
            .Descendants<C.PieChart>().Single();
        var labels = new C.DataLabels();
        labels.AddChild(new C.ShowValue { Val = true }, true);
        labels.AddChild(new C.DataLabel(new C.Index { Val = 0U },
            new C.ShowValue { Val = false }), true);
        native.AddChild(labels, true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        chart.UpdateData(new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Status", new[] { 5d, 6d })
        }));
        native = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.PieChart>().Single();
        Assert.NotNull(native.GetFirstChild<C.DataLabels>()?.GetFirstChild<C.DataLabel>());
    }
}
