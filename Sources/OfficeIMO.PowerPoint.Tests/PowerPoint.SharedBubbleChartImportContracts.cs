using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests;

public class PowerPointSharedBubbleChartImportContractTests {
    [Fact]
    public void BubbleChart_DrawsNoOutlineWhenNoneIsStored() {
        using PowerPointDocument presentation = CreateDocument(out PowerPointChart chart);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.BubbleChartSeries series = markup
            .Descendants<C.BubbleChartSeries>().Single();

        series.GetFirstChild<C.ChartShapeProperties>()!
            .RemoveAllChildren<A.Outline>();

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.False(snapshot.Data.Series[0].ShowMarkerOutline);
    }

    [Fact]
    public void BubbleChart_PreservesMultilineChartAndAxisTitles() {
        using PowerPointDocument presentation = CreateDocument(out PowerPointChart chart);
        chart.Title("Chart title").ScatterXAxisTitle("Axis title");
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.Chart nativeChart = markup.GetFirstChild<C.Chart>()!;
        SetMultilineText(nativeChart.GetFirstChild<C.Title>()!
            .GetFirstChild<C.ChartText>()!, "Risk", "Return", "Portfolio");
        C.ValueAxis horizontalAxis = nativeChart.GetFirstChild<C.PlotArea>()!
            .Elements<C.ValueAxis>().Single(axis =>
                axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
        SetMultilineText(horizontalAxis.GetFirstChild<C.Title>()!
            .GetFirstChild<C.ChartText>()!, "Expected", "return", "percent");

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Risk" + Environment.NewLine + "Return" +
            Environment.NewLine + "Portfolio", snapshot.Title);
        Assert.Equal("Expected" + Environment.NewLine + "return" +
            Environment.NewLine + "percent", snapshot.Layout.CategoryAxisTitle);
    }

    [Fact]
    public void BubbleChart_RejectsFormulaBackedSeriesNameWithoutCache() {
        using PowerPointDocument presentation = CreateDocument(out PowerPointChart chart);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.SeriesText seriesText = markup.Descendants<C.BubbleChartSeries>().Single()
            .GetFirstChild<C.SeriesText>()!;
        Assert.NotNull(seriesText.GetFirstChild<C.StringReference>());
        seriesText.GetFirstChild<C.StringReference>()!
            .RemoveAllChildren<C.StringCache>();

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void BubbleChart_UpdateRejectsMissingEmbeddedWorkbookBeforeMutation() {
        using PowerPointDocument presentation = CreateDocument(out PowerPointChart chart);
        using var fixture = PowerPointPackageFixture.LoadEdited(presentation, package => {
            var part = package.PresentationPart!.SlideParts.Single().ChartParts.Single();
            part.DeletePart(Assert.Single(part.GetPartsOfType<EmbeddedPackagePart>()));
        });
        chart = fixture.Slides.Single().Charts.Single();
        string originalChartXml = PowerPointPackageFixture.ReadChartSpace(chart).OuterXml;

        Assert.Throws<NotSupportedException>(() => chart.UpdateData(CreateData(3D, 5D, 16D)));
        Assert.Equal(originalChartXml, PowerPointPackageFixture.ReadChartSpace(chart).OuterXml);
    }

    [Fact]
    public void BubbleChart_HidesLegendEntriesByTheirPlaceInTheFile() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create(new MemoryStream());
        var data = new OfficeChartData(new[] { "1" }, new[] {
            OfficeSeries.CreateBubble(
                "First", new[] { 1D }, new[] { 2D }, new[] { 4D }),
            OfficeSeries.CreateBubble(
                "Second", new[] { 3D }, new[] { 4D }, new[] { 9D })
        });
        PowerPointChart chart = presentation.AddSlide().AddChart(
            OfficeChartType.Bubble, data);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.Chart nativeChart = markup.GetFirstChild<C.Chart>()!;
        C.BubbleChartSeries[] series = nativeChart
            .Descendants<C.BubbleChartSeries>().ToArray();
        series[0].Index!.Val = 5U;
        series[0].Order!.Val = 1U;
        series[1].Index!.Val = 9U;
        series[1].Order!.Val = 0U;
        C.Legend legend = nativeChart.GetFirstChild<C.Legend>()!;
        legend.InsertAfter(new C.LegendEntry(
            new C.Index { Val = 0U }, new C.Delete { Val = true }),
            legend.GetFirstChild<C.LegendPosition>());

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Second", snapshot.Data.Series[0].Name);
        Assert.True(snapshot.Data.Series[0].ShowInLegend);
        Assert.False(snapshot.Data.Series[1].ShowInLegend);
    }

    [Fact]
    public void BubbleChart_RejectsInsetSeriesOutlineAlignment() {
        using PowerPointDocument presentation = CreateDocument(out PowerPointChart chart);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        A.Outline outline = markup.Descendants<C.BubbleChartSeries>().Single()
            .GetFirstChild<C.ChartShapeProperties>()!
            .GetFirstChild<A.Outline>()!;

        outline.Alignment = A.PenAlignmentValues.Insert;
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.False(chart.TryGetOfficeSnapshot(out _));

        outline.Alignment = A.PenAlignmentValues.Center;
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void BubbleChart_LeavesOutBubblesInHiddenWorkbookRows() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.Bubble, new OfficeChartData(new[] { "1", "3" },
            new[] { OfficeSeries.CreateBubble("Portfolio", new[] { 1D, 3D }, new[] { 2D, 5D }, new[] { 4D, 6D }) }));
        PowerPointPackageFixture.EditChartWorkbook(chart, workbook => {
            S.Row row = workbook.WorkbookPart!.WorksheetParts.Single()
                .Worksheet!.Descendants<S.Row>().Single(item =>
                    item.RowIndex?.Value == 2U);
            row.Hidden = true;
            row.Ancestors<S.Worksheet>().Single().Save();
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));

        OfficeSeries series = Assert.Single(snapshot.Data.Series);
        Assert.Equal(new[] { 3D }, series.XValues);
        Assert.Equal(new[] { 5D }, series.Values);
        Assert.Equal(new[] { 6D }, series.BubbleSizes);
    }

    [Fact]
    public void BubbleChart_IgnoresHiddenWorkbookRowsOutsideReferencedRanges() {
        using PowerPointDocument presentation = CreateDocument(out PowerPointChart chart);
        PowerPointPackageFixture.EditChartWorkbook(chart, workbook => {
            S.Worksheet worksheet = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.GetFirstChild<S.SheetData>()!.Append(new S.Row { RowIndex = 1000U, Hidden = true });
            worksheet.Save();
        });

        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void BubbleChart_HasNoChartLevelBubble3DWhichOfficeRefuses() {
        using PowerPointDocument presentation = CreateDocument(out PowerPointChart chart);

        chart.ClearDataLabels().DataLabels();

        C.BubbleChart nativeChart = PowerPointPackageFixture.ReadChartSpace(chart)
            .Descendants<C.BubbleChart>().Single();
        Assert.Null(nativeChart.GetFirstChild<C.Bubble3D>());
        Assert.NotNull(nativeChart.GetFirstChild<C.BubbleChartSeries>()!.GetFirstChild<C.Bubble3D>());
        Assert.True(nativeChart.ChildElements.ToList().IndexOf(
            nativeChart.GetFirstChild<C.DataLabels>()!) <
            nativeChart.ChildElements.ToList().IndexOf(
                nativeChart.GetFirstChild<C.BubbleScale>()!));
        Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
    }

    [Fact]
    public void BubbleChart_SavingAFileFromEarlierVersionsRepairsIt() {
        using PowerPointDocument created = CreateDocument(out _);
        using var stream = new MemoryStream();
        created.Save(stream);
        using (PresentationDocument package = PresentationDocument.Open(stream, true)) {
            ChartPart part = package.PresentationPart!.SlideParts.Single().ChartParts.Single();
            part.ChartSpace!.Descendants<C.BubbleScale>().Single().InsertBeforeSelf(new C.Bubble3D { Val = false });
        }

        using PowerPointDocument loaded = PowerPointDocument.Load(new MemoryStream(stream.ToArray()));
        using var saved = new MemoryStream();
        loaded.Save(saved);

        using PresentationDocument reopened = PresentationDocument.Open(saved, false);
        C.BubbleChart repaired = reopened.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!.Descendants<C.BubbleChart>().Single();
        Assert.Null(repaired.GetFirstChild<C.Bubble3D>());
        Assert.NotNull(repaired.GetFirstChild<C.BubbleChartSeries>()!.GetFirstChild<C.Bubble3D>());
    }

    [Fact]
    public void BubbleChart_UpdatedPointColorsPrecedePreservedTrendline() {
        using PowerPointDocument presentation = CreateDocument(out PowerPointChart chart);
        chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear));

        chart.UpdateData(CreateData(3D, 5D, 16D,
            new OfficeColor?[] { OfficeColor.Parse("#445566") }));

        C.BubbleChartSeries series = PowerPointPackageFixture.ReadChartSpace(chart)
            .Descendants<C.BubbleChartSeries>().Single();
        Assert.True(series.ChildElements.ToList().IndexOf(
            series.GetFirstChild<C.DataPoint>()!) <
            series.ChildElements.ToList().IndexOf(
                series.GetFirstChild<C.Trendline>()!));
        Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
    }

    private static PowerPointDocument CreateDocument(out PowerPointChart chart) {
        PowerPointDocument presentation =
            PowerPointDocument.Create(new MemoryStream());
        chart = presentation.AddSlide().AddChart(
            OfficeChartType.Bubble, CreateData(1D, 2D, 4D));
        return presentation;
    }

    private static OfficeChartData CreateData(double x, double y, double size,
        OfficeColor?[]? pointColors = null) =>
        new(new[] { x.ToString(System.Globalization.CultureInfo.InvariantCulture) },
            new[] {
                OfficeSeries.CreateBubble(
                    "Portfolio", new[] { x }, new[] { y }, new[] { size },
                    pointColors: pointColors)
            });

    private static void SetMultilineText(C.ChartText chartText,
        string firstLine, string secondLine, string secondParagraph) {
        C.RichText richText = chartText.GetFirstChild<C.RichText>()!;
        richText.RemoveAllChildren<A.Paragraph>();
        richText.Append(
            new A.Paragraph(
                new A.Run(new A.Text { Text = firstLine }),
                new A.Break(),
                new A.Run(new A.Text { Text = secondLine })),
            new A.Paragraph(
                new A.Run(new A.Text { Text = secondParagraph })));
    }
}
