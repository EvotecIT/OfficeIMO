using System.Reflection;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordSharedChartPdfTests {
    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.ColumnClustered)]
    public void ChartWithThousandsOfPointsIsDrawnInPdf(OfficeChartType kind) {
        const int points = 6_000;
        using var document = WordDocument.Create();
        document.AddChart(kind, new OfficeChartData(Enumerable.Range(1, points).Select(day => "Day " + day).ToArray(),
            new[] { new OfficeSeries("Readings", Enumerable.Range(1, points).Select(day => (double)(day % 97)).ToArray()) }));

        var conversion = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });

        Assert.NotEmpty(conversion.Value.ToBytes());
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "unsupported-chart");
    }

    [Fact]
    public void NativeThreeDimensionalPointStyleIsFlattenedForPdf() {
        using var document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Pie,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Status", new[] { 7d, 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            C.PlotArea plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            C.PieChart pie = plot.GetFirstChild<C.PieChart>()!;
            var pie3d = new C.Pie3DChart();
            foreach (var child in pie.ChildElements) pie3d.Append(child.CloneNode(true));
            plot.ReplaceChild(pie3d, pie);
            C.PieChartSeries series = pie3d.GetFirstChild<C.PieChartSeries>()!;
            var point = new C.DataPoint(new C.Index { Val = 0 });
            point.AddChild(new C.ChartShapeProperties(new A.Shape3DType(new A.BevelTop())), true);
            series.AddChild(point, true);
        });

        MethodInfo factory = typeof(WordPdfConverterExtensions).GetMethod("TryCreateNativeWordChartSnapshot",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { chart, null, null };
        Assert.True((bool)factory.Invoke(null, arguments)!);
        Assert.IsType<OfficeChartSnapshot>(arguments[1]);
        Assert.NotEmpty(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void ExplodedSliceSurvivesNativePdfProjection(OfficeChartType kind) {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        using var document = WordDocument.Create();
        WordChart chart = document.AddChart(kind,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Status", new[] { 7d, 3d }) {
                PointExplosions = new[] { 25, 0 }
            } }));
        MethodInfo factory = typeof(WordPdfConverterExtensions).GetMethod("TryCreateNativeWordChartSnapshot",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { chart, null, null };
        Assert.True((bool)factory.Invoke(null, arguments)!);
        OfficeChartSnapshot projected = Assert.IsType<OfficeChartSnapshot>(arguments[1]);
        Assert.Equal(new[] { 25, 0 }, projected.Data.Series.Single().PointExplosions);
        var options = new WordPdfExportOptions { IncludePageNumbers = false };
        var conversion = document.ConvertToPdfWithEvidence(options);
        conversionReport = conversion.Report;
        Assert.NotEmpty(conversion.Value.ToBytes());
        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "unsupported-chart");
    }

    [Theory]
    [InlineData("empty")]
    [InlineData("noFill")]
    [InlineData("noFillOutline")]
    [InlineData("emptyEffectList")]
    public void DefaultLegendShapeDoesNotDisableSingleChartPdfWithDataTable(string appearance) {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        using var document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Count", new[] { 4d }) }));
        WordChartXml.Edit(document, chart, space => {
            C.Chart native = space.GetFirstChild<C.Chart>()!;
            native.PlotArea!.AddChild(new C.DataTable(), true);
            C.Legend legend = native.GetFirstChild<C.Legend>()!;
            var properties = new C.ChartShapeProperties();
            if (appearance != "empty") properties.Append(new A.NoFill());
            if (appearance == "noFillOutline") properties.Append(new A.Outline(new A.NoFill()));
            if (appearance == "emptyEffectList") properties.Append(new A.EffectList());
            legend.AddChild(properties, true);
        });

        MethodInfo factory = typeof(WordPdfConverterExtensions).GetMethod("TryCreateNativeWordChartSnapshot",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { chart, null, null };
        Assert.True((bool)factory.Invoke(null, arguments)!);
        Assert.IsType<OfficeChartSnapshot>(arguments[1]);
        var options = new WordPdfExportOptions { IncludePageNumbers = false };
        var conversion = document.ConvertToPdfWithEvidence(options);
        conversionReport = conversion.Report;
        byte[] pdfBytes = conversion.Value.ToBytes();
        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "unsupported-chart");
        using var pdf = PdfPigDocument.Open(new MemoryStream(pdfBytes));
        Assert.Single(pdf.GetPages());
    }

    [Fact]
    public void LineChartWithThousandsOfLabelsStaysInThePdf() {
        const int points = 6_000;
        using var document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Line, new OfficeChartData(
            Enumerable.Range(0, points).Select(index => "P" + index).ToArray(),
            new[] { new OfficeSeries("Dense", Enumerable.Range(0, points).Select(index => (double)(index % 7)).ToArray()) }));
        WordChartXml.Edit(document, chart, space => {
            foreach (C.DataLabels old in space.Descendants<C.DataLabels>().ToList()) old.Remove();
            C.LineChartSeries series = space.Descendants<C.LineChartSeries>().Single();
            series.AddChild(new C.DataLabels(
                new C.ShowLegendKey { Val = false }, new C.ShowValue { Val = true }, new C.ShowCategoryName { Val = false },
                new C.ShowSeriesName { Val = false }, new C.ShowPercent { Val = false }, new C.ShowBubbleSize { Val = false }), true);
        });

        var conversion = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });

        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "unsupported-chart");
        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "chart-quality" && warning.Message.Contains("too many overlapping labels"));
    }

    [Fact]
    public void LongLineChartWithAFixedAxisStaysInThePdf() {
        const int points = 2_000;
        using var document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Line, new OfficeChartData(
            Enumerable.Range(0, points).Select(index => "P" + index).ToArray(),
            new[] { new OfficeSeries("Long", Enumerable.Range(0, points).Select(index => (double)(index % 7)).ToArray()) }));
        WordChartXml.Edit(document, chart, space => {
            // The file declares a longer cache than a new chart may have.
            foreach (C.PointCount count in space.Descendants<C.LineChartSeries>().Single().Descendants<C.PointCount>().Where(item => item.Val! == points)) count.Val = 200_000;
            C.Scaling scaling = space.Descendants<C.ValueAxis>().First().GetFirstChild<C.Scaling>()!;
            scaling.AddChild(new C.MaxAxisValue { Val = 10D }, true);
        });

        var conversion = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });

        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "unsupported-chart");
    }

    [Fact]
    public void ImportedPieLegendFrameUsesQualifiedSharedStyleInPdf() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string path = Path.Combine(AppContext.BaseDirectory, "Documents", "Charts", "LibreOffice", "status-pie.docx");
        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.Charts);
        Assert.True(chart.TryGetOfficeSnapshot(out var shared));
        Assert.NotNull(shared.Style.LegendBorderColor);

        MethodInfo factory = typeof(WordPdfConverterExtensions).GetMethod("TryCreateNativeWordChartSnapshot",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { chart, null, null };
        Assert.True((bool)factory.Invoke(null, arguments)!);
        var projected = Assert.IsType<OfficeChartSnapshot>(arguments[1]);
        Assert.Equal(shared.Style.LegendBackgroundColor, projected.Style.LegendBackgroundColor);
        Assert.Equal(shared.Style.LegendBorderColor, projected.Style.LegendBorderColor);
        Assert.Equal(shared.Style.LegendBorderWidth, projected.Style.LegendBorderWidth);

        var options = new WordPdfExportOptions { IncludePageNumbers = false };
        var conversion = document.ConvertToPdfWithEvidence(options);
        conversionReport = conversion.Report;
        byte[] pdfBytes = conversion.Value.ToBytes();
        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "unsupported-chart");
        using var pdf = PdfPigDocument.Open(new MemoryStream(pdfBytes));
        Assert.Single(pdf.GetPages());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SharedCharts_RenderAllLayersAndBubbleDataInPdf(bool bubble) {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        using var document = WordDocument.Create();
        var data = bubble ? new OfficeChartData(new[] { "1", "2" }, new[] {
            OfficeSeries.CreateBubble("Measured", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 5d, 20d }, OfficeColor.Parse("#224466")) }) :
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Columns", new[] { 100d, 200d }),
                new OfficeSeries("Ratio", new[] { 1d, 2d }) {
                    Color = OfficeColor.Parse("#224466"),
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                } });
        document.AddChart(bubble ? OfficeChartType.Bubble : OfficeChartType.ColumnClustered, data, new OfficeChartOptions { Title = "Shared chart" });
        var options = new WordPdfExportOptions { IncludePageNumbers = false };
        string path = Path.Combine(Path.GetTempPath(), "officeimo-shared-chart-" + Guid.NewGuid().ToString("N") + ".pdf");
        try {
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(path)).Report;
            Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "unsupported-chart");
            using var pdf = PdfPigDocument.Open(path);
            string text = string.Join(" ", pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text));
            Assert.Contains("Shared chart", text);
            Assert.Contains(bubble ? "Measured" : "Ratio", text);
            if (!bubble) Assert.Contains("Columns", text);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
