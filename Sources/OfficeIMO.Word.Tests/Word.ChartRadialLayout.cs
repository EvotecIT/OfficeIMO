using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartRadialLayoutTests {
    [Theory]
    [InlineData("361", "50")]
    [InlineData("0", "9")]
    [InlineData("invalid", "50")]
    [InlineData("9999999999999", "50")]
    public void RadialGeometry_MalformedChartWarnsWithoutAbortingWordPdf(string angle, string hole) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Surrounding document content");
        WordChart chart = document.AddChart(OfficeChartType.Doughnut,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Status", new[] { 1d }) }))
            .SetRadialLayout(OfficeChartRadialLayout.Default);
        WordChartXml.Edit(document, chart, space => {
            var native = space.Descendants<C.DoughnutChart>().Single();
            native.GetFirstChild<C.FirstSliceAngle>()!.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("", "val", "", angle));
            native.GetFirstChild<C.HoleSize>()!.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("", "val", "", hole));
        });
        var options = new WordPdfExportOptions();
        var result = document.ConvertToPdfWithEvidence(options);
        byte[] pdf = result.Value.ToBytes();
        Assert.Contains(result.Report.Warnings, warning => warning.Code == "native-body-chart-unsupported" && warning.Message.Contains("invalid pie rotation"));
        using var rendered = UglyToad.PdfPig.PdfDocument.Open(pdf);
        Assert.Contains("Surrounding document content", rendered.GetPage(1).Text);
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void RadialGeometry_PersistsThroughReopenAndDataUpdate(OfficeChartType kind) {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Status", new[] { 7d, 3d }) });
        using WordDocument authored = WordDocument.Create();
        authored.AddChart(kind,data).SetRadialLayout(new OfficeChartRadialLayout(135, 75));
        using var bytes = new MemoryStream();
        authored.Save(bytes);
        bytes.Position = 0;
        using WordDocument reopened = WordDocument.Load(bytes);
        WordChart chart = reopened.Charts.Single();
        chart.SetData(kind, data);
        Assert.True(chart.TryGetSnapshot(out WordChartInfo snapshot));
        Assert.Equal(135, snapshot.RadialLayout.FirstSliceAngleDegrees);
        Assert.Equal(kind == OfficeChartType.Doughnut ? 75 : 50, snapshot.RadialLayout.DoughnutHolePercent);
        Assert.Empty(reopened.ValidateDocument());
    }
}
