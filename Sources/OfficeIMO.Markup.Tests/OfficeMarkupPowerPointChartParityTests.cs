using OfficeIMO.Drawing;
using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests.Markup;

public class OfficeMarkupPowerPointChartParityTests {
    [Theory]
    [InlineData("line", OfficeChartType.Line)]
    [InlineData("bar", OfficeChartType.BarClustered)]
    [InlineData("clustered-bar", OfficeChartType.BarClustered)]
    [InlineData("stackedbar", OfficeChartType.BarStacked)]
    [InlineData("stacked-column", OfficeChartType.ColumnStacked)]
    [InlineData("pie", OfficeChartType.Pie)]
    [InlineData("donut", OfficeChartType.Doughnut)]
    [InlineData("scatter", OfficeChartType.Scatter)]
    [InlineData("area", OfficeChartType.Area)]
    [InlineData("unknown", OfficeChartType.ColumnClustered)]
    public void PowerPointChartTokensMatchBetweenDirectExportAndCSharpEmitter(
        string chartType, OfficeChartType expectedKind) {
        string markup = $$"""
            ---
            profile: presentation
            ---

            # Chart parity

            @slide {
              layout: blank
            }

            ::chart type={{chartType}} title="Parity"
            X,Value
            1,10
            2,20
            3,30
            """;
        OfficeMarkupParseResult parsed = OfficeMarkupParser.Parse(markup);
        Assert.False(parsed.HasErrors);
        string emittedCode = new OfficeMarkupCSharpEmitter().Emit(parsed.Document);
        Assert.Contains($"OfficeChartType.{expectedKind}", emittedCode, StringComparison.Ordinal);

        string outputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
        try {
            parsed.Document.SaveAsPowerPoint(outputPath, new MarkupPowerPointExportOptions {
                    MermaidDiagramsAsImages = false
                });

            using PowerPointDocument presentation = PowerPointDocument.Load(
                outputPath, new PowerPointLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            PowerPointChart chart = Assert.Single(presentation.Slides.SelectMany(slide => slide.Charts));
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(expectedKind, snapshot.ChartType);
            if (expectedKind is OfficeChartType.Pie or OfficeChartType.Doughnut) {
                Assert.Equal(9D, snapshot.Layout.DataLabelFontSize.ToPoints());
                Assert.Equal(OfficeColor.Parse("#172033"), snapshot.Style.DataLabelTextColor);
            }
        } finally {
            if (File.Exists(outputPath)) File.Delete(outputPath);
        }
    }
}
