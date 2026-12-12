using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;
using OfficeIMO.Markup.Word;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests.Markup;

public sealed class OfficeMarkupWordChartTests {
    [Theory]
    [InlineData("line", OfficeChartType.Line)]
    [InlineData("area", OfficeChartType.Area)]
    [InlineData("column", OfficeChartType.ColumnClustered)]
    [InlineData("stacked-column", OfficeChartType.ColumnStacked)]
    [InlineData("bar", OfficeChartType.BarClustered)]
    [InlineData("stacked-bar", OfficeChartType.BarStacked)]
    [InlineData("pie", OfficeChartType.Pie)]
    [InlineData("doughnut", OfficeChartType.Doughnut)]
    [InlineData("donut", OfficeChartType.Doughnut)]
    public void WordChart_PreservesTheRequestedNativeFamily(string type, OfficeChartType expected) {
        string markup = "::chart type=" + type + " title=Status\nCategory,Value\nPass,8\nUnknown,2\nFail,1\n";
        var parsed = OfficeMarkupParser.Parse(markup);
        Assert.False(parsed.HasErrors);
        using WordDocument document = parsed.Document.ToWord();
        Assert.True(Assert.Single(document.Charts).TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(expected, snapshot.ChartKind);
        Assert.Equal(new[] { "Pass", "Unknown", "Fail" }, snapshot.Data.Categories);
        Assert.Equal(new double[] { 8, 2, 1 }, snapshot.Data.Series[0].Values);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData("1,8\n2,1", OfficeChartType.Scatter)]
    [InlineData("Pass,8\nFail,1", OfficeChartType.ColumnClustered)]
    public void ScatterCharts_NeedNumericCategories(string rows, OfficeChartType expected) {
        string chart = "::chart type=scatter title=Status\nCategory,Value\n" + rows + "\n";

        using WordDocument document = OfficeMarkupParser.Parse(chart).Document.ToWord();
        Assert.True(Assert.Single(document.Charts).TryGetOfficeSnapshot(out OfficeChartSnapshot word));
        Assert.Equal(expected, word.ChartKind);

        using PowerPointDocument presentation = OfficeMarkupParser.Parse("---\nprofile: presentation\n---\n# Status\n\n" + chart).Document.ToPowerPoint();
        Assert.True(Assert.Single(presentation.Slides[0].Charts).TryGetOfficeSnapshot(out OfficeChartSnapshot slide));
        Assert.Equal(expected, slide.ChartKind);
    }

    [Fact]
    public void PowerPointPie_DrawsTheFirstOfSeveralValueColumns() {
        using PowerPointDocument presentation = OfficeMarkupParser.Parse(
            "---\nprofile: presentation\n---\n# Status\n\n::chart type=pie title=Status\nCategory,First,Second\nPass,8,3\nFail,1,4\n").Document.ToPowerPoint();

        Assert.True(Assert.Single(presentation.Slides[0].Charts).TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(new double[] { 8, 1 }, Assert.Single(snapshot.Data.Series).Values);
    }
}
