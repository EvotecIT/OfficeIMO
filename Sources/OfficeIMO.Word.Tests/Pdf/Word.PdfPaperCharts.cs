using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;
using Xunit;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordPdfPaperChartsTests {
    [Theory]
    [InlineData(2, 1D)]
    [InlineData(4, 1D)]
    [InlineData(32, 5D)]
    [InlineData(40, 5D)]
    [InlineData(100, 10D)]
    [InlineData(2000, 200D)]
    public void SetCountAxis_PdfProjection_PreservesZeroAndReadableIntegerTicks(int count, double interval) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.BarClustered, new OfficeChartData(new[] { "Passed", "Failed" },
            new[] { new OfficeSeries("Checks", new double[] { count, 1 }) { Color = OfficeColor.Parse("276749") } }),
            new WordChartOptions { Title = "Outcome counts" });
        chart.CountAxis().CountAxis().PaperStyle();
        Assert.True(WordPdfConverterExtensions.TryCreateNativeWordChartSnapshot(chart, out var snapshot, out string? warning), warning);
        Assert.NotNull(snapshot);
        Assert.Equal(0D, snapshot!.Layout.VerticalAxisMinimum ?? snapshot.Layout.HorizontalAxisMinimum);
        Assert.Equal(interval, snapshot.Layout.VerticalAxisMajorUnit ?? snapshot.Layout.HorizontalAxisMajorUnit);
        Assert.True((snapshot.Layout.VerticalAxisMaximum ?? snapshot.Layout.HorizontalAxisMaximum) > count);
        Assert.Equal(OfficeChartDataLabelPosition.OutsideEnd, snapshot.Layout.DataLabelPosition);
        Assert.Equal("202428", snapshot.Style.TitleColor.ToRgbHex());
        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes();
        Assert.Contains("Outcome counts", PdfDocument.Load(new System.IO.MemoryStream(bytes)).ExtractText());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DataTable_WithPaperFrameOrCountAxisRetainsNativeSeries(bool countAxis) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.BarClustered, new OfficeChartData(new[] { "Passed", "Failed" },
            new[] { new OfficeSeries("Checks", new double[] { 4, 1 }) { Color = OfficeColor.Blue } }),
            new WordChartOptions { Title = "Evidence counts" });
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.PlotArea!.AddChild(new C.DataTable(), true));
        if (countAxis) chart.CountAxis();
        else chart.PaperStyle();
        Assert.True(WordPdfConverterExtensions.TryCreateNativeWordChartSnapshot(chart, out var snapshot, out string? warning), warning);
        Assert.Equal(2, Assert.Single(snapshot!.Data.Series).Values.Count);
        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes();
        Assert.Contains("Evidence counts", PdfDocument.Load(new System.IO.MemoryStream(bytes)).ExtractText());
    }

    // The area of this chart is stored where only the simple reader takes it from.
    [Fact]
    public void SeriesWhosePointsAreAllHiddenHasNoLegendEntry() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Passed", "Failed" },
            new[] { new OfficeSeries("Checks", new double[] { 4, 1 }) }), new WordChartOptions());
        chart.SetLegend(OfficeChartLegendPosition.Right);
        WordChartXml.Edit(document, chart, space => {
            C.Chart native = space.GetFirstChild<C.Chart>()!;
            native.Descendants<C.VaryColors>().First().Val = true;
            foreach (uint point in new uint[] { 1, 0 }) native.Legend!.InsertAfter(new C.LegendEntry(new C.Index { Val = point }, new C.Delete { Val = true }), native.Legend.LegendPosition);
            native.AppendChild(new C.ShapeProperties());
        });
        Assert.True(WordPdfConverterExtensions.TryCreateNativeWordChartSnapshot(chart, out var snapshot, out string? warning), warning);

        Assert.True(snapshot!.Layout.ListsPointsInLegend);
        Assert.Equal(new[] { 0, 1 }, snapshot.Layout.HiddenCategoryLegendIndexes);
        string[] texts = OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        Assert.DoesNotContain("Checks", texts);
        Assert.Single(texts, "Passed");
    }

    [Theory]
    [InlineData("clustered", true)]
    [InlineData("stacked", false)]
    [InlineData("percentStacked", false)]
    [InlineData("line", false)]
    [InlineData("area", false)]
    [InlineData("doughnut", false)]
    [InlineData("pie", true)]
    public void PaperCountLabels_OnlyRequestOutsideEndForSupportedGroups(string kind, bool outsideEnd) {
        using WordDocument document = WordDocument.Create();
        OfficeChartType type = kind switch {
            "pie" => OfficeChartType.Pie,
            "doughnut" => OfficeChartType.Doughnut,
            "line" => OfficeChartType.Line,
            "area" => OfficeChartType.Area,
            "stacked" => OfficeChartType.BarStacked,
            "percentStacked" => OfficeChartType.BarStacked100,
            _ => OfficeChartType.BarClustered
        };
        WordChart chart = document.AddChart(type, new OfficeChartData(new[] { "Passed", "Failed" },
            new[] { new OfficeSeries("Checks", new double[] { 4, 1 }) }), new WordChartOptions { Title = "Counts" });
        chart.PaperStyle().PaperStyle();
        Assert.NotEmpty(WordChartXml.Read(chart).Descendants<C.DataLabels>());
        Assert.All(WordChartXml.Read(chart).Descendants<C.DataLabels>(), labels => {
            if (outsideEnd) Assert.Equal(C.DataLabelPositionValues.OutsideEnd, labels.GetFirstChild<C.DataLabelPosition>()!.Val!.Value);
            else Assert.Null(labels.GetFirstChild<C.DataLabelPosition>());
            Assert.True(labels.GetFirstChild<C.ShowValue>()!.Val!.Value);
            Assert.False(labels.GetFirstChild<C.ShowPercent>()!.Val!.Value);
        });
    }

    [Fact]
    public void SetPaperStyle_PiePdfProjection_RemovesChartSpaceBorder() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "Passed", "Failed" },
            new[] { new OfficeSeries("Values", new double[] { 2, 1 }) }), new WordChartOptions { Title = "Outcomes" });
        chart.PaperStyle(percentageLabels: true);
        Assert.True(WordPdfConverterExtensions.TryCreateNativeWordChartSnapshot(chart, out var snapshot, out string? warning), warning);
        Assert.False(snapshot!.Style.ShowBorder);
        Assert.False(snapshot.Style.ShowBackground);
    }
}
