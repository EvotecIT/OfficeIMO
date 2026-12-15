using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Wordprocessing;

using OfficeIMO.Word;

using Xunit;

using Color = OfficeIMO.OfficeColor;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains chart-related tests.
    /// </summary>
    public partial class Word {
        [Fact]
        public void Test_BasicWordWithCharts() {
            var filePath = Path.Combine(_directoryWithFiles, "BasicWordWithCharts.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {

                List<string> categories = new List<string>() {
                    "Food", "Housing", "Mix", "Data"
                };

                var paragraphToTest = document.AddParagraph("Test showing adding chart right to existing paragraph");

                // adding charts to document
                document.AddParagraph("This is a bar chart");
                var barChart1 = document.AddChart(OfficeChartType.ColumnClustered, ChartData(categories,
                    ChartSeries("Brazil", new double[] { 10, 35, 18, 23 }, OfficeIMO.OfficeColor.Brown),
                    ChartSeries("Poland", new double[] { 13, 20, 230, 150 }, OfficeIMO.OfficeColor.Green),
                    ChartSeries("USA", new double[] { 10, 35, 18, 23 }, OfficeIMO.OfficeColor.AliceBlue)));

                var barXml = WordChartXml.Read(barChart1).GetFirstChild<Chart>()!.PlotArea!.GetFirstChild<BarChart>()!;
                Assert.Equal(BarGroupingValues.Clustered, barXml.BarGrouping!.Val!.Value);
                Assert.Equal(BarDirectionValues.Column, barXml.BarDirection!.Val!.Value);
                Assert.True(document.Paragraphs.Count == 3);

                Assert.True(document.Sections[0].Charts.Count == 1);
                Assert.True(document.Charts.Count == 1);

                var lineChart = paragraphToTest.AddChart(OfficeChartType.Line, ChartData(categories,
                    ChartSeries("USA", new double[] { 10, 35, 18, 23 }, OfficeIMO.OfficeColor.AliceBlue),
                    ChartSeries("Brazil", new double[] { 10, 35, 300, 18 }, OfficeIMO.OfficeColor.Brown),
                    ChartSeries("Poland", new double[] { 13, 20, 230, 150 }, OfficeIMO.OfficeColor.Green)));

                Assert.True(document.Sections[0].Charts.Count == 2);
                Assert.True(document.Charts.Count == 2);

                var paragraph2 = document.AddParagraph("This is a pie chart - but assigned to paragraph");
                var pieChart1 = paragraph2.AddChart(OfficeChartType.Pie,
                    ChartData(new[] { "Poland", "Poland", "Poland" }, new OfficeSeries("Values", new double[] { 1, 10, 20 })));

                Assert.True(document.Sections[0].Charts.Count == 3);
                Assert.True(document.Charts.Count == 3);

                document.AddSection();

                var paragraph4 = document.AddParagraph("Adding a line chart as required 2 - but assigned to paragraph");
                var lineChart4 = paragraph4.AddChart(OfficeChartType.Line, ChartData(categories,
                    ChartSeries("USA", new double[] { 10, 35, 18, 23 }, OfficeIMO.OfficeColor.AliceBlue),
                    ChartSeries("Brazil", new double[] { 10, 35, 300, 18 }, OfficeIMO.OfficeColor.Brown),
                    ChartSeries("Poland", new double[] { 13, 20, 230, 150 }, OfficeIMO.OfficeColor.Green)));

                Assert.True(paragraph4.IsChart == false);

                Assert.True(document.Paragraphs[7].IsChart == true);
                  Assert.True(document.Paragraphs[7].Chart!.RoundedCorners == false);
                lineChart4.RoundedCorners = true;
                  Assert.True(document.Paragraphs[7].Chart!.RoundedCorners == true);

                  document.Paragraphs[7].Chart!.RoundedCorners = false;
                  Assert.True(document.Paragraphs[7].Chart!.RoundedCorners == false);

                Assert.True(lineChart4.RoundedCorners == false);

                Assert.True(document.Sections[0].ParagraphsCharts.Count == 3);
                Assert.True(document.Sections[0].Charts.Count == 3);
                Assert.True(document.Sections[1].Charts.Count == 1);
                Assert.True(document.Sections[1].ParagraphsCharts.Count == 1);
                Assert.True(document.Charts.Count == 4);
                Assert.True(document.ParagraphsCharts.Count == 4);

                var areaChart = document.AddChart(OfficeChartType.Area, ChartData(categories,
                    ChartSeries("USA", new double[] { 10, 35, 18, 23 }, OfficeIMO.OfficeColor.Brown),
                    ChartSeries("Brazil", new double[] { 10, 35, 300, 13 }, OfficeIMO.OfficeColor.Green),
                    ChartSeries("Poland", new double[] { 10, 35, 230, 150 }, OfficeIMO.OfficeColor.AliceBlue)),
                    new OfficeChartOptions { Title = "AreaChart" });

                areaChart.Legend(OfficeChartLegendPosition.Top);

                Assert.True(document.Sections[0].ParagraphsCharts.Count == 3);
                Assert.True(document.Sections[0].Charts.Count == 3);
                Assert.True(document.Sections[1].Charts.Count == 2);
                Assert.True(document.Sections[1].ParagraphsCharts.Count == 2);
                Assert.True(document.Charts.Count == 5);
                Assert.True(document.ParagraphsCharts.Count == 5);

                var scatter = document.AddChart(OfficeChartType.Scatter, ChartData(new[] { "1", "2" },
                    new OfficeSeries("data", new double[] { 2, 1 }) { XValues = new double[] { 1, 2 }, Color = Color.Red }));
                var scatterXml = WordChartXml.Read(scatter).GetFirstChild<Chart>()!.PlotArea!.GetFirstChild<ScatterChart>();
                Assert.NotNull(scatterXml);

                var radar = document.AddChart(OfficeChartType.Radar, ChartData(categories, ChartSeries("USA", new double[] { 1, 2, 3, 4 }, Color.Green)));
                var radarXml = WordChartXml.Read(radar).GetFirstChild<Chart>()!.PlotArea!.GetFirstChild<RadarChart>();
                Assert.NotNull(radarXml);

                var bar3d = document.AddChart(OfficeChartType.Bar3DClustered, ChartData(categories, ChartSeries("USA", new double[] { 1, 2, 3, 4 }, Color.Blue)));
                var bar3dXml = WordChartXml.Read(bar3d).GetFirstChild<Chart>()!.PlotArea!.GetFirstChild<Bar3DChart>();
                Assert.NotNull(bar3dXml);

                var pie3d = document.AddChart(OfficeChartType.Pie3D, ChartData(new[] { "Poland", "USA" }, new OfficeSeries("Values", new double[] { 10, 20 })));
                var pie3dXml = WordChartXml.Read(pie3d).GetFirstChild<Chart>()!.PlotArea!.GetFirstChild<Pie3DChart>();
                Assert.NotNull(pie3dXml);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {

                Assert.True(document.Sections[0].Charts.Count == 3);
                Assert.True(document.Sections[1].Charts.Count == 6);
                Assert.True(document.Charts.Count == 9);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var maxId = document.Charts.SelectMany(existing => WordChartXml.Read(existing).GetFirstChild<Chart>()!
                      .Descendants<AxisId>())
                    .Max(a => a.Val!.Value);

                var chart = document.AddChart(OfficeChartType.ColumnClustered, ChartData(new[] { "A", "B" }, ChartSeries("T", new double[] { 1, 2 }, Color.Blue)));

                var newIds = WordChartXml.Read(chart).GetFirstChild<Chart>()!
                      .Descendants<AxisId>().Select(a => a.Val!.Value);

                Assert.True(newIds.Min() > maxId);
                var validation = document.ValidateDocument();
                var chartErrors = validation.Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0,
                    FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_ChartsValidation() {
            var filePath = Path.Combine(_directoryWithFiles, "ChartsValidation.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var categories = new List<string> { "A", "B", "C" };
                document.AddChart(OfficeChartType.ColumnClustered, ChartData(categories, ChartSeries("Series", new double[] { 1, 2, 3 }, Color.Blue)));
                document.AddChart(OfficeChartType.Scatter, ChartData(new[] { "1", "2", "3" },
                    new OfficeSeries("Data", new double[] { 3, 2, 1 }) { XValues = new double[] { 1, 2, 3 }, Color = Color.Red }));

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var valid = document.ValidateDocument();
                var chartErrors = valid.Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0,
                    FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_ChartsWithDecimalValues() {
            var filePath = Path.Combine(_directoryWithFiles, "ChartsWithDecimalValues.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                // Test decimal values that could cause culture-dependent serialization issues
                var decimalValues = new[] { 20.2, 15.7, 8.9, 12.4 };

                // Test Pie Chart with decimal values
                document.AddParagraph("Pie Chart with Decimal Values:");
                document.AddChart(OfficeChartType.Pie, ChartData(new[] { "Category A", "Category B", "Category C" },
                    new OfficeSeries("Values", decimalValues.Take(3))), new OfficeChartOptions { Title = "Pie Chart Test" });

                // Test Bar Chart with decimal values
                document.AddParagraph("Bar Chart with Decimal Values:");
                document.AddChart(OfficeChartType.ColumnClustered, ChartData(new[] { "Q1", "Q2", "Q3", "Q4" },
                    ChartSeries("Sales", decimalValues, Color.Blue)), new OfficeChartOptions { Title = "Bar Chart Test" });

                // Test Line Chart with decimal values
                document.AddParagraph("Line Chart with Decimal Values:");
                document.AddChart(OfficeChartType.Line, ChartData(new[] { "Jan", "Feb", "Mar", "Apr" },
                    ChartSeries("Growth", decimalValues, Color.Red)), new OfficeChartOptions { Title = "Line Chart Test" });

                document.Save();
            }

            // Verify document can be loaded and validates correctly
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(3, document.Charts.Count);

                var validation = document.ValidateDocument();
                var chartErrors = validation.Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0,
                    FormatValidationErrors(chartErrors));

                // Verify the document can be saved again (full round-trip test)
                document.Save();
            }
        }

        [Fact]
        public void Test_ChartsInTableCells_AppearInDocumentAggregatesAfterReload() {
            var filePath = Path.Combine(_directoryWithFiles, "ChartsInTableCells.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var table = document.AddTable(2, 2);
                var paragraph = table.Rows[0].Cells[1].AddParagraph();
                paragraph.AddChart(OfficeChartType.Pie, ChartData(new[] { "North America", "EMEA", "APAC" },
                    new OfficeSeries("Revenue", new double[] { 125000, 98000, 143000 })), new OfficeChartOptions { Title = "Revenue" });

                Assert.Single(document.ParagraphsCharts);
                Assert.Single(document.Charts);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.ParagraphsCharts);
                Assert.Single(document.Charts);
                Assert.Contains(document.Tables[0].Rows[0].Cells[1].Paragraphs, p => p.IsChart);
            }
        }

        [Fact]
        public void Test_AreaChartWithLegend() {
            var filePath = Path.Combine(_directoryWithFiles, "AreaChartWithLegend.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var categories = new List<string> { "Food", "Housing", "Mix", "Data" };

                // Create area chart with legend (this was causing validation errors before the fix)
                document.AddChart(OfficeChartType.Area, ChartData(categories,
                    ChartSeries("Brazil", new double[] { 100, 1, 18, 230 }, Color.Brown),
                    ChartSeries("Poland", new double[] { 13, 20, 230, 150 }, Color.Green),
                    ChartSeries("USA", new double[] { 10, 305, 18, 23 }, Color.AliceBlue)),
                    new OfficeChartOptions { Title = "Area Chart" }).Legend(OfficeChartLegendPosition.Top);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.Charts);

                var validation = document.ValidateDocument();
                var chartErrors = validation.Where(v => v.Description.Contains("chart") || v.Description.Contains("legend")).ToList();
                Assert.True(chartErrors.Count == 0,
                    FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_LegendPositioning() {
            var filePath = Path.Combine(_directoryWithFiles, "LegendPositioning.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var categories = new List<string> { "A", "B", "C" };

                // Test different legend positions to ensure they all validate correctly
                var positions = new[] {
                    OfficeChartLegendPosition.Top,
                    OfficeChartLegendPosition.Bottom,
                    OfficeChartLegendPosition.Left,
                    OfficeChartLegendPosition.Right
                };

                foreach (var position in positions) {
                    document.AddChart(OfficeChartType.ColumnClustered, ChartData(categories, ChartSeries("Data", new double[] { 1, 2, 3 }, Color.Blue)),
                        new OfficeChartOptions { Title = $"Chart with {position} Legend" }).Legend(position);
                }

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(4, document.Charts.Count);

                var validation = document.ValidateDocument();
                var chartErrors = validation.Where(v => v.Description.Contains("chart") || v.Description.Contains("legend")).ToList();
                Assert.True(chartErrors.Count == 0,
                    FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_AxisTitleFormatting() {
            var filePath = Path.Combine(_directoryWithFiles, "AxisTitleFormatting.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var categories = new List<string> { "A", "B" };
                document.AddChart(OfficeChartType.ColumnClustered, ChartData(categories, ChartSeries("Data", new double[] { 1, 2 }, Color.Blue)))
                    .CategoryAxisTitle("X Axis")
                    .ValueAxisTitle("Y Axis")
                    .CategoryAxisTitleTextStyle(fontSize: global::OfficeIMO.OfficeLength.Points(14), color: Color.Red, fontFamily: "Arial")
                    .ValueAxisTitleTextStyle(fontSize: global::OfficeIMO.OfficeLength.Points(14), color: Color.Red, fontFamily: "Arial");

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var chart = WordChartXml.Read(document.Charts[0]).GetFirstChild<Chart>()!;
                var catAxis = chart.PlotArea!.GetFirstChild<CategoryAxis>()!;
                var valAxis = chart.PlotArea!.GetFirstChild<ValueAxis>()!;

                var catTitle = catAxis.GetFirstChild<Title>()!;
                var valTitle = valAxis.GetFirstChild<Title>()!;

                var catProps = catTitle.Descendants<DocumentFormat.OpenXml.Drawing.DefaultRunProperties>().First();
                var valProps = valTitle.Descendants<DocumentFormat.OpenXml.Drawing.DefaultRunProperties>().First();

                Assert.NotNull(catProps.FontSize);
                Assert.Equal(1400, (int)catProps.FontSize!.Value!);
                Assert.Equal("Arial", catProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.LatinFont>()!.Typeface);
                var catColor = catProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>()!.Val!;
                Assert.Equal(Color.Red.ToRgbHex(), catColor);

                Assert.NotNull(valProps.FontSize);
                Assert.Equal(1400, (int)valProps.FontSize!.Value!);
                Assert.Equal("Arial", valProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.LatinFont>()!.Typeface);
                var valColor = valProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>()!.Val!;
                Assert.Equal(Color.Red.ToRgbHex(), valColor);

                var validation = document.ValidateDocument();
                var chartErrors = validation.Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0,
                    FormatValidationErrors(chartErrors));
            }
        }
        [Fact]
        public void Test_ComboChartBarAndLine() {
            var filePath = Path.Combine(_directoryWithFiles, "ComboChart.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var categories = new List<string> { "A", "B", "C" };
                document.AddChart(OfficeChartType.ColumnClustered, ChartData(categories,
                    ChartSeries("Sales", new double[] { 1, 2, 3 }, Color.Blue),
                    ChartSeries("Trend", new double[] { 3, 2, 1 }, Color.Red) with { ChartType = OfficeChartType.Line }));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.Charts);
                var c = WordChartXml.Read(document.Charts[0]).GetFirstChild<Chart>()!;
                var bar = c.PlotArea!.GetFirstChild<BarChart>();
                var line = c.PlotArea!.GetFirstChild<LineChart>();
                Assert.NotNull(bar);
                Assert.NotNull(line);
                var barIds = bar!.Elements<AxisId>().Select(a => a.Val!.Value!).ToList();
                var lineIds = line!.Elements<AxisId>().Select(a => a.Val!.Value!).ToList();
                Assert.Equal(barIds, lineIds);
                var seriesIdx = bar.Elements<BarChartSeries>().Select(s => s.Index!.Val!.Value!)
                    .Concat(line.Elements<LineChartSeries>().Select(s => s.Index!.Val!.Value!))
                    .ToList();
                Assert.Equal(seriesIdx.Count, seriesIdx.Distinct().Count());

                var validation = document.ValidateDocument();
                var chartErrors = validation.Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0,
                    FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_ChartLegendCanBeShownMovedAndHidden() {
            using var document = WordDocument.Create();
            var chart = document.AddChart(OfficeChartType.ColumnClustered,
                ChartData(new[] { "A", "B" }, ChartSeries("One", new double[] { 1, 2 }, Color.Blue), ChartSeries("Two", new double[] { 2, 1 }, Color.Red)));

            chart.Legend(OfficeChartLegendPosition.Bottom, overlay: true);
            var legend = WordChartXml.Read(chart).GetFirstChild<Chart>()!.GetFirstChild<Legend>()!;
            Assert.Equal(LegendPositionValues.Bottom, legend.LegendPosition!.Val!.Value);
            Assert.True(legend.GetFirstChild<Overlay>()!.Val!.Value);

            chart.Legend(OfficeChartLegendPosition.Left);
            var chartXml = WordChartXml.Read(chart).GetFirstChild<Chart>()!;
            legend = Assert.Single(chartXml.Elements<Legend>());
            Assert.Equal(LegendPositionValues.Left, legend.LegendPosition!.Val!.Value);
            Assert.False(legend.GetFirstChild<Overlay>()!.Val!.Value);

            chart.HideLegend();
            Assert.Null(WordChartXml.Read(chart).GetFirstChild<Chart>()!.GetFirstChild<Legend>());
        }

        [Fact]
        public void Test_ChartAxisTitlesTargetTheRequestedAxisGroup() {
            var filePath = Path.Combine(_directoryWithFiles, "ChartSecondaryAxisTitles.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddChart(OfficeChartType.ColumnClustered, ChartData(new[] { "A", "B", "C" },
                        ChartSeries("Sales", new double[] { 10, 20, 30 }, Color.Blue),
                        ChartSeries("Rate", new double[] { 0.1, 0.5, 0.9 }, Color.Red) with {
                            ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary
                        }))
                    .ValueAxisTitle("Amount")
                    .ValueAxisTitle("Rate", OfficeChartAxisGroup.Secondary)
                    .ValueAxisTitleTextStyle(bold: true, italic: true, axisGroup: OfficeChartAxisGroup.Secondary);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var plot = WordChartXml.Read(document.Charts[0]).GetFirstChild<Chart>()!.PlotArea!;
                uint primaryValueAxis = plot.GetFirstChild<BarChart>()!.Elements<AxisId>().ElementAt(1).Val!.Value;
                uint secondaryValueAxis = plot.GetFirstChild<LineChart>()!.Elements<AxisId>().ElementAt(1).Val!.Value;
                var primary = plot.Elements<ValueAxis>().Single(axis => axis.AxisId!.Val!.Value == primaryValueAxis);
                var secondary = plot.Elements<ValueAxis>().Single(axis => axis.AxisId!.Val!.Value == secondaryValueAxis);

                Assert.Equal("Amount", primary.GetFirstChild<Title>()!.InnerText);
                Assert.Equal("Rate", secondary.GetFirstChild<Title>()!.InnerText);
                var secondaryRun = secondary.GetFirstChild<Title>()!.Descendants<DocumentFormat.OpenXml.Drawing.RunProperties>().First();
                Assert.True(secondaryRun.Bold!.Value);
                Assert.True(secondaryRun.Italic!.Value);
                Assert.Null(primary.GetFirstChild<Title>()!.Descendants<DocumentFormat.OpenXml.Drawing.DefaultRunProperties>().First().Bold);

                var chartErrors = document.ValidateDocument().Where(v => v.Description.Contains("chart")).ToList();
                Assert.True(chartErrors.Count == 0, FormatValidationErrors(chartErrors));
            }
        }

        [Fact]
        public void Test_ChartAxisTitleIsRemovedWithEmptyText() {
            using var document = WordDocument.Create();
            var chart = document.AddChart(OfficeChartType.ColumnClustered, ChartData(new[] { "A" }, ChartSeries("One", new double[] { 1 }, Color.Blue)))
                .CategoryAxisTitle("Quarter");
            Assert.NotNull(WordChartXml.Read(chart).GetFirstChild<Chart>()!.PlotArea!.GetFirstChild<CategoryAxis>()!.GetFirstChild<Title>());

            chart.CategoryAxisTitle(string.Empty);
            Assert.Null(WordChartXml.Read(chart).GetFirstChild<Chart>()!.PlotArea!.GetFirstChild<CategoryAxis>()!.GetFirstChild<Title>());
        }

        [Theory]
        [InlineData(OfficeChartType.BarStacked)]
        [InlineData(OfficeChartType.Column3DClustered)]
        [InlineData(OfficeChartType.Pie3D)]
        public void Test_ChartUpdateDataKeepsTheChartType(OfficeChartType type) {
            var filePath = Path.Combine(_directoryWithFiles, $"ChartUpdateData{type}.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddChart(type, ChartData(new[] { "A", "B" }, ChartSeries("One", new double[] { 1, 2 }, Color.Blue)),
                    new OfficeChartOptions { Title = "Kept" });
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.Charts[0].UpdateData(ChartData(new[] { "X", "Y", "Z" }, new OfficeSeries("Two", new double[] { 5, 6, 7 })));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordChart chart = document.Charts[0];
                Assert.Equal("Kept", chart.Title);
                Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
                Assert.Equal(new[] { "X", "Y", "Z" }, snapshot.Data.Categories);
                Assert.Equal("Two", Assert.Single(snapshot.Data.Series).Name);
                Assert.Equal(new double[] { 5, 6, 7 }, snapshot.Data.Series[0].Values);

                var plot = WordChartXml.Read(chart).GetFirstChild<Chart>()!.PlotArea!;
                switch (type) {
                    case OfficeChartType.BarStacked:
                        var bar = plot.GetFirstChild<BarChart>()!;
                        Assert.Equal(BarDirectionValues.Bar, bar.BarDirection!.Val!.Value);
                        Assert.Equal(BarGroupingValues.Stacked, bar.BarGrouping!.Val!.Value);
                        break;
                    case OfficeChartType.Column3DClustered:
                        Assert.Equal(BarDirectionValues.Column, plot.GetFirstChild<Bar3DChart>()!.BarDirection!.Val!.Value);
                        break;
                    default:
                        Assert.NotNull(plot.GetFirstChild<Pie3DChart>());
                        break;
                }
            }
        }

        [Fact]
        public void Test_ChartSeriesAndPointIndexesAreZeroBasedInPlotOrder() {
            using var document = WordDocument.Create();
            var chart = document.AddChart(OfficeChartType.ColumnClustered, ChartData(new[] { "A", "B" },
                ChartSeries("One", new double[] { 1, 2 }, Color.Blue),
                ChartSeries("Two", new double[] { 2, 1 }, Color.Blue)));

            chart.SetSeriesColor(1, Color.Red)
                .SetDataPointStyle(0, 1, new OfficeChartPointStyle(fillColor: Color.Green));

            var series = WordChartXml.Read(chart).GetFirstChild<Chart>()!.PlotArea!.GetFirstChild<BarChart>()!.Elements<BarChartSeries>().ToList();
            Assert.Equal(Color.Red.ToRgbHex(), SeriesFill(series[1]));
            Assert.Equal(Color.Blue.ToRgbHex(), SeriesFill(series[0]));
            var point = Assert.Single(series[0].Elements<DataPoint>());
            Assert.Equal(1U, point.Index!.Val!.Value);
            Assert.Empty(series[1].Elements<DataPoint>());

            Assert.Throws<ArgumentOutOfRangeException>(() => chart.SetSeriesColor(2, Color.Red));
            Assert.Throws<ArgumentOutOfRangeException>(() => chart.SetDataPointStyle(-1, 0, null));
            Assert.Throws<ArgumentOutOfRangeException>(() => chart.SetDataPointStyle(0, -1, null));

            static string? SeriesFill(BarChartSeries item) => item.ChartShapeProperties!.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                .GetFirstChild<DocumentFormat.OpenXml.Drawing.RgbColorModelHex>()!.Val!.Value;
        }

        [Fact]
        public void Test_ComboChartAreaBarAndLineShareOneAxisPair() {
            using WordDocument document = WordDocument.Create();
            document.AddChart(OfficeChartType.Area, ChartData(new[] { "a", "b" },
                ChartSeries("Area", new double[] { 1, 2 }, Color.Red),
                ChartSeries("Bar", new double[] { 3, 4 }, Color.Blue) with { ChartType = OfficeChartType.ColumnClustered },
                ChartSeries("Line", new double[] { 5, 6 }, Color.Green) with { ChartType = OfficeChartType.Line }));

            PlotArea plotArea = WordChartXml.Read(document.Charts[0]).GetFirstChild<Chart>()!.PlotArea!;
            uint categoryAxis = Assert.Single(plotArea.Elements<CategoryAxis>()).AxisId!.Val!.Value;
            Assert.Single(plotArea.Elements<ValueAxis>());
            Assert.All(new DocumentFormat.OpenXml.OpenXmlCompositeElement[] { plotArea.GetFirstChild<AreaChart>()!, plotArea.GetFirstChild<BarChart>()!, plotArea.GetFirstChild<LineChart>()! },
                group => Assert.Equal(categoryAxis, group.Elements<AxisId>().First().Val!.Value));
            var chartErrors = document.ValidateDocument().Where(v => v.Description.Contains("chart")).ToList();
            Assert.True(chartErrors.Count == 0, FormatValidationErrors(chartErrors));
        }

        private static OfficeChartData ChartData(IEnumerable<string> categories, params OfficeSeries[] series) =>
            new(categories, series);

        private static OfficeSeries ChartSeries(string name, IEnumerable<double> values, OfficeIMO.OfficeColor color) =>
            new(name, values) { Color = color };
    }
}
