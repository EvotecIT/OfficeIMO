using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void WordToMarkdown_VisualFallbackKeepsSmallAuthoredChartSize() {
            using var document = WordDocument.Create();
            var chart = document.AddChart(OfficeChartType.Pie,                new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Share", new[] { 3d, 1d }) }));
            chart.Size(OfficeIMO.OfficeLength.Pixels(200),OfficeIMO.OfficeLength.Pixels(100));
            Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
            string markdown = document.ToMarkdown(new WordMarkdownExportOptions { VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri }).ToMarkdown();
            const string prefix = "data:image/svg+xml;base64,";
            int start = markdown.IndexOf(prefix, StringComparison.Ordinal);
            Assert.True(start >= 0, markdown);
            start += prefix.Length;
            string svg = Encoding.UTF8.GetString(Convert.FromBase64String(markdown.Substring(start, markdown.IndexOf(')', start) - start)));
            Assert.Contains("viewBox=\"0 0 " + snapshot.Width.ToPoints().ToString(System.Globalization.CultureInfo.InvariantCulture) + " " +
                snapshot.Height.ToPoints().ToString(System.Globalization.CultureInfo.InvariantCulture) + "\"", svg);
        }

        [Fact]
        public void WordToMarkdown_ChartLabelsFollowTheCulture() {
            using var document = WordDocument.Create();
            document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 0.35d }) }))
                .DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true, NumberFormat = "0.00" });
            string markdown = document.ToMarkdown(new WordMarkdownExportOptions {
                VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri, Culture = System.Globalization.CultureInfo.GetCultureInfo("de-DE")
            }).ToMarkdown();
            const string prefix = "data:image/svg+xml;base64,";
            int start = markdown.IndexOf(prefix, StringComparison.Ordinal) + prefix.Length;
            Assert.Contains(">0,35<", Encoding.UTF8.GetString(Convert.FromBase64String(markdown.Substring(start, markdown.IndexOf(')', start) - start))));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void WordToMarkdown_VisualFallbackUsesSharedBubbleAndCombinationProjection(bool bubble) {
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
            string markdown = document.ToMarkdown(new WordMarkdownExportOptions { VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri }).ToMarkdown();
            const string prefix = "data:image/svg+xml;base64,";
            int start = markdown.IndexOf(prefix, StringComparison.Ordinal);
            Assert.True(start >= 0, markdown);
            start += prefix.Length;
            string svg = Encoding.UTF8.GetString(Convert.FromBase64String(markdown.Substring(start, markdown.IndexOf(')', start) - start)));
            Assert.Contains("Shared chart", svg);
            Assert.Contains("#224466", svg);
            Assert.Contains(bubble ? "Measured" : "Ratio", svg);
        }
    }
}
