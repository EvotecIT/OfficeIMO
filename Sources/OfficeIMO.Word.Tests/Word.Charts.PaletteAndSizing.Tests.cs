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
        public void Test_PiePalette_SemanticOutcomes(bool workbookData) {
            var filePath = Path.Combine(_directoryWithFiles, $"Chart.Pie.SemanticPalette.{workbookData}.docx");

            using (var doc = WordDocument.Create(filePath)) {
                WordChart pie;
                if (workbookData) {
                    pie = doc.AddChart(OfficeChartType.Pie, new OfficeIMO.Drawing.OfficeChartData(new[] { "Passed", "Failed", "Skipped" },
                        new[] { new OfficeIMO.Drawing.OfficeSeries("Rules", new[] { 42d, 30d, 5d }) }));
                } else {
                    pie = doc.AddEmptyChart("Rules outcome",false,OfficeIMO.OfficeLength.Pixels(600),OfficeIMO.OfficeLength.Pixels(320));
                    pie.AddPie("Passed", 42);
                    pie.AddPie("Failed", 30);
                    pie.AddPie("Skipped", 5);
                }
                pie.AddLegend(OfficeChartLegendPosition.Right);

                pie.ApplyPalette(WordChart.WordChartPalette.Professional, semanticOutcomes: true, applyToPies: true, applyToSeries: false)
                   .WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));

                doc.Save();
            }

            using (var doc = WordDocument.Load(filePath)) {
                var chart = WordChartXml.Read(Assert.Single(doc.Charts)).GetFirstChild<Chart>()!;
                var pie = chart.PlotArea!.GetFirstChild<PieChart>()!;
                var series = pie.GetFirstChild<PieChartSeries>()!;
                var dpts = series.Elements<DataPoint>().OrderBy(d => d.Index!.Val!.Value).ToList();

                // Expected semantic colors (hex)
                var passed = Color.Parse("#2fb344").ToRgbHex();
                var failed = Color.Parse("#f76707").ToRgbHex();
                var skipped = Color.Parse("#868e96").ToRgbHex();

                string ColorOf(DataPoint dpt)
                    => dpt.GetFirstChild<ChartShapeProperties>()!
                           .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                           .GetFirstChild<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>()!.Val!;

                Assert.Equal(passed, ColorOf(dpts[0]));
                Assert.Equal(failed, ColorOf(dpts[1]));
                Assert.Equal(skipped, ColorOf(dpts[2]));

                // Validation should pass
                var validation = doc.ValidateDocument();
                var chartErrors = validation.Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0, FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_BarPalette_ColorBlindSafe() {
            var filePath = Path.Combine(_directoryWithFiles, "Chart.Bar.ColorBlindSafe.docx");

            using (var doc = WordDocument.Create(filePath)) {
                var categories = new[] { "Q1", "Q2", "Q3", "Q4" }.ToList();
                var bar = doc.AddEmptyChart("Quarterly",false,OfficeIMO.OfficeLength.Pixels(600),OfficeIMO.OfficeLength.Pixels(320));
                bar.AddCategories(categories);
                bar.AddBar("EMEA", new[] { 10, 12, 14, 18 }, Color.Black);
                bar.AddBar("APAC", new[] { 9, 11, 15, 20 }, Color.Black);
                bar.AddBar("AMER", new[] { 8, 10, 16, 19 }, Color.Black);

                bar.ApplyPalette(WordChart.WordChartPalette.ColorBlindSafe)
                   .WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));

                doc.Save();
            }

            using (var doc = WordDocument.Load(filePath)) {
                var chart = WordChartXml.Read(Assert.Single(doc.Charts)).GetFirstChild<Chart>()!;
                var bar = chart.PlotArea!.GetFirstChild<BarChart>()!;
                var series = bar.Elements<BarChartSeries>().OrderBy(s => s.Index!.Val!.Value).ToList();

                string ColorOf(BarChartSeries s)
                    => s.GetFirstChild<ChartShapeProperties>()!
                         .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                         .GetFirstChild<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>()!.Val!;

                // First three Okabe–Ito colors, normalized to hex without '#'
                var expected = new[] {
                    Color.Parse("#0072B2").ToRgbHex(),
                    Color.Parse("#E69F00").ToRgbHex(),
                    Color.Parse("#009E73").ToRgbHex()
                };
                Assert.Equal(expected[0], ColorOf(series[0]));
                Assert.Equal(expected[1], ColorOf(series[1]));
                Assert.Equal(expected[2], ColorOf(series[2]));

                var validation = doc.ValidateDocument();
                var chartErrors = validation.Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0, FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_FitToPageContentWidth_SetsInlineExtent() {
            var filePath = Path.Combine(_directoryWithFiles, "Chart.FitWidth.docx");

            using (var doc = WordDocument.Create(filePath)) {
                var ch = doc.AddEmptyChart("Full width",false,OfficeIMO.OfficeLength.Pixels(400),OfficeIMO.OfficeLength.Pixels(240));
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
        public void Test_SetSeriesColor_OverridesPalette() {
            var filePath = Path.Combine(_directoryWithFiles, "Chart.SeriesColorOverride.docx");

            using (var doc = WordDocument.Create(filePath)) {
                var categories = new[] { "A", "B", "C" }.ToList();
                var line = doc.AddEmptyChart("KPIs",false,OfficeIMO.OfficeLength.Pixels(600),OfficeIMO.OfficeLength.Pixels(320));
                line.AddCategories(categories);
                line.AddLine("Throughput", new[] { 1, 2, 3 }.ToList(), Color.Black);
                line.AddLine("Latency", new[] { 3, 2, 1 }.ToList(), Color.Black);
                line.ApplyPalette(WordChart.WordChartPalette.MonochromeGray)
                    .SetSeriesColor(1, Color.Parse("#d63939"));
                doc.Save();
            }

            using (var doc = WordDocument.Load(filePath)) {
                var c = WordChartXml.Read(Assert.Single(doc.Charts)).GetFirstChild<Chart>()!;
                var line = c.PlotArea!.GetFirstChild<LineChart>()!;
                var series = line.Elements<LineChartSeries>().OrderBy(s => s.Index!.Val!.Value).ToList();
                var s1 = series[1];
                var hex = s1.GetFirstChild<ChartShapeProperties>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>()!.Val!;
                Assert.Equal(Color.Parse("#d63939").ToRgbHex(), hex);
                Assert.Empty(doc.ValidateDocument());
            }
        }
    }
}
