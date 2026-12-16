using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartSurfaceWidthQualificationTests {
    [Theory]
    [InlineData("chart")]
    [InlineData("plot")]
    [InlineData("legend")]
    [InlineData("axis")]
    [InlineData("grid")]
    public void VisibleZeroWidthSurface_ProjectsAsHairlineWithoutChangingNativeChart(string target) {
        using var document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Line,            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d })
            }));
        DocumentFormat.OpenXml.OpenXmlCompositeElement Owner(C.ChartSpace space) {
            C.Chart native = space.GetFirstChild<C.Chart>()!;
            return target switch {
                "chart" => space,
                "plot" => native.PlotArea!,
                "legend" => native.GetFirstChild<C.Legend>()!,
                "axis" => native.PlotArea!.Elements<C.ValueAxis>().Single(),
                _ => native.PlotArea!.Elements<C.ValueAxis>().Single().GetFirstChild<C.MajorGridlines>()!
            };
        }
        WordChartXml.Edit(document, chart, space => {
            var added = new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })) {
                Width = 0
            };
            if (target == "chart" || target == "plot") Owner(space).AddChild(new C.ShapeProperties(added), true);
            else Owner(space).AddChild(new C.ChartShapeProperties(added), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        double? projectedWidth = target switch {
            "chart" => snapshot.Style.ChartBorderWidth?.ToPoints(),
            "plot" => snapshot.Style.PlotAreaBorderWidth?.ToPoints(),
            "legend" => snapshot.Style.LegendBorderWidth?.ToPoints(),
            "axis" => snapshot.Style.ValueAxisLineWidth?.ToPoints(),
            _ => snapshot.Style.ValueGridlineWidth?.ToPoints()
        };
        Assert.Equal(0.25, projectedWidth);
        A.Outline outline = Owner(WordChartXml.Read(chart)).Elements()
            .Single(element => element is C.ShapeProperties || element is C.ChartShapeProperties).GetFirstChild<A.Outline>()!;
        Assert.Equal(0, outline.Width!.Value);
    }

    [Fact]
    public void NoFillZeroWidthOutline_RemainsProjectable() {
        using var document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Line,            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d })
            }));
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.PlotArea!
            .AddChild(new C.ShapeProperties(new A.Outline(new A.NoFill()) { Width = 0 }), true));
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }
}
