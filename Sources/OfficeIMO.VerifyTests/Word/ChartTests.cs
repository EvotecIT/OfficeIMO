using OfficeIMO;
using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;
using VerifyXunit;
using Xunit;

namespace OfficeIMO.VerifyTests.Word;

/// <summary>
/// Tests generating documents that contain charts.
/// </summary>
public class ChartTests {
    [Fact]
    public async Task AddingMultipleCharts() {
        using var document = WordDocument.Create();
        var categories = new List<string> {
            "Food", "Housing", "Mix", "Data"
        };

        document.AddParagraph("This is a bar chart");
        document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(categories, new[] {
            new OfficeSeries("Brazil", new double[] { 10, 35, 18, 23 }) { Color = Color.Brown },
            new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = Color.Green },
            new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = Color.AliceBlue }
        }));

        document.AddParagraph("This is a bar chart");
        document.AddChart(OfficeChartType.BarClustered, new OfficeChartData(categories.Take(1), new[] {
            new OfficeSeries("USA", new double[] { 15 }) { Color = Color.Cyan }
        }), new WordChartOptions { RoundedCorners = true });

        document.AddParagraph("This is a pie chart");
        document.AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "Poland", "USA", "Brazil" }, new[] {
            new OfficeSeries("Values", new double[] { 15, 25, 60 })
        }));

        document.AddParagraph("Adding a line chart as required 1");
        var lineData = new OfficeChartData(categories, new[] {
            new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = Color.AliceBlue },
            new OfficeSeries("Brazil", new double[] { 10, 35, 300, 18 }) { Color = Color.Brown },
            new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = Color.Green }
        });
        document.AddChart(OfficeChartType.Line, lineData);

        document.AddParagraph("Adding a line chart as required 2");
        document.AddChart(OfficeChartType.Line, lineData);

        document.AddParagraph("Adding a 3-D line chart");
        document.AddChart(OfficeChartType.Line3D, new OfficeChartData(categories, new[] {
            new OfficeSeries("USA", new double[] { 5, 2, 3, 4 }) { Color = Color.Purple }
        }));

        document.AddParagraph("Adding a 3-D area chart");
        document.AddChart(OfficeChartType.Area3D, new OfficeChartData(categories, new[] {
            new OfficeSeries("USA", new double[] { 5, 2, 3, 4 }) { Color = Color.DarkBlue }
        }));

        await Verifier.Verify(document);
    }

}
