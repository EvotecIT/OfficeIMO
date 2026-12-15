using Xunit;
using OfficeIMO.Word;
using DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml.Drawing.Charts;
using Color = OfficeIMO.OfficeColor;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_PieSliceColors_FromPointColorsAndSetPieSliceColor(bool loaded) {
            var filePath = Path.Combine(_directoryWithFiles, $"Chart.Pie.SliceColors.{loaded}.docx");
            var passed = Color.Parse("#2fb344");
            var failed = Color.Parse("#f76707");
            var skipped = Color.Parse("#868e96");

            using (var doc = WordDocument.Create(filePath)) {
                WordChart pie = doc.AddChart(OfficeChartType.Pie, new OfficeIMO.OfficeChartData(new[] { "Passed", "Failed", "Skipped" },
                        new[] { new OfficeIMO.OfficeSeries("Rules", new[] { 42d, 30d, 5d }) { PointColors = new OfficeIMO.OfficeColor?[] { passed, failed, Color.Black } } }),
                    new OfficeIMO.OfficeChartOptions { Title = "Rules outcome" })
                    .Legend(OfficeChartLegendPosition.Right)
                    .WidthToPageContent(1.0, OfficeIMO.OfficeLength.Pixels(320));
                if (!loaded) pie.SetPieSliceColor(2, skipped);
                doc.Save();
            }

            if (loaded) {
                using var doc = WordDocument.Load(filePath);
                Assert.Single(doc.Charts).SetPieSliceColor(2, skipped);
                Assert.Throws<ArgumentOutOfRangeException>(() => doc.Charts[0].SetPieSliceColor(-1, skipped));
                doc.Save();
            }

            using (var doc = WordDocument.Load(filePath)) {
                var chart = WordChartXml.Read(Assert.Single(doc.Charts)).GetFirstChild<Chart>()!;
                var series = chart.PlotArea!.GetFirstChild<PieChart>()!.GetFirstChild<PieChartSeries>()!;
                var dpts = series.Elements<DataPoint>().OrderBy(d => d.Index!.Val!.Value).ToList();

                string ColorOf(DataPoint dpt)
                    => dpt.GetFirstChild<ChartShapeProperties>()!
                           .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                           .GetFirstChild<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>()!.Val!;

                Assert.Equal(3, dpts.Count);
                Assert.Equal(passed.ToRgbHex(), ColorOf(dpts[0]));
                Assert.Equal(failed.ToRgbHex(), ColorOf(dpts[1]));
                Assert.Equal(skipped.ToRgbHex(), ColorOf(dpts[2]));

                var chartErrors = doc.ValidateDocument().Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0, FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_FitToPageContentWidth_SetsInlineExtent() {
            var filePath = Path.Combine(_directoryWithFiles, "Chart.FitWidth.docx");

            using (var doc = WordDocument.Create(filePath)) {
                var ch = doc.AddChart(OfficeChartType.ColumnClustered,
                    new OfficeIMO.OfficeChartData(new[] { "A" }, new[] { new OfficeIMO.OfficeSeries("Values", new[] { 1d }) }),
                    new OfficeIMO.OfficeChartOptions { Title = "Full width", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });
                ch.WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(240));
                doc.Save();
            }

            using (var doc = WordDocument.Load(filePath)) {
                // Compute expected EMUs from page size (Letter) and Normal margins
                var sect = doc.Sections.First();
                double widthTwips = checked((uint?)(sect.PageSetup.Size.Width?.ToTwips())).GetValueOrDefault(); // twips
                double leftTwips = checked((uint)(sect.PageSetup.Margins.Left.GetValueOrDefault().ToTwips()))!;
                double rightTwips = checked((uint)(sect.PageSetup.Margins.Right.GetValueOrDefault().ToTwips()))!;
                double contentInches = (widthTwips - leftTwips - rightTwips) / 1440.0;
                long expectedCx = (long)System.Math.Round(contentInches * 914400); // EMUs
                long expectedCy = (long)System.Math.Round((240.0 / 96.0) * 914400); // 240px -> inches -> EMUs

                var inline = WordPartXml.Body(doc)
                    .Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline>().First();
                var extent = inline.Extent;
                Assert.NotNull(extent);
                var cx = extent!.Cx!.Value!;
                var cy = extent!.Cy!.Value!;

                Assert.Equal(expectedCx, cx);
                Assert.Equal(expectedCy, cy);
            }
        }

        [Fact]
        public void Test_SetSeriesColor_OverridesTheAuthoredSeriesColor() {
            var filePath = Path.Combine(_directoryWithFiles, "Chart.SeriesColorOverride.docx");

            using (var doc = WordDocument.Create(filePath)) {
                doc.AddChart(OfficeChartType.Line, new OfficeIMO.OfficeChartData(new[] { "A", "B", "C" }, new[] {
                        new OfficeIMO.OfficeSeries("Throughput", new[] { 1d, 2d, 3d }) { Color = Color.Black },
                        new OfficeIMO.OfficeSeries("Latency", new[] { 3d, 2d, 1d }) { Color = Color.Black }
                    }), new OfficeIMO.OfficeChartOptions { Title = "KPIs" })
                    .SetSeriesColor(1, Color.Parse("#d63939"));
                doc.Save();
            }

            using (var doc = WordDocument.Load(filePath)) {
                var c = WordChartXml.Read(Assert.Single(doc.Charts)).GetFirstChild<Chart>()!;
                var line = c.PlotArea!.GetFirstChild<LineChart>()!;
                var series = line.Elements<LineChartSeries>().OrderBy(s => s.Index!.Val!.Value).ToList();
                string LineColor(LineChartSeries item) => item.GetFirstChild<ChartShapeProperties>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>()!.Val!;
                Assert.Equal(Color.Parse("#d63939").ToRgbHex(), LineColor(series[1]));
                Assert.Equal(Color.Black.ToRgbHex(), LineColor(series[0]));
                Assert.Empty(doc.ValidateDocument());
            }
        }
    }
}
