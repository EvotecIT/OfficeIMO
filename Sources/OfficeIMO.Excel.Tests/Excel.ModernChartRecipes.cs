using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ModernChartRecipes_CreateInspectableCompatibleCharts() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernChartRecipes.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Dashboard");

                ExcelChart histogram = sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 1d, 2d, 2d, 3d, 4d, 5d }) }),
                    new ExcelChartOptions { UseClassicChart = true, Histogram = { BinCount = 2 } });
                Assert.Equal(OfficeChartType.ColumnClustered, histogram.ChartType);
                Assert.True(histogram.TryGetChartData(out OfficeChartData histogramData));
                Assert.Equal(new[] { "1 – 3", "3 – 5" }, histogramData.Categories);
                Assert.Equal(new[] { 3d, 3d }, Assert.Single(histogramData.Series).Values);

                ExcelChart pareto = sheet.AddChart(OfficeChartType.Pareto, new OfficeChartData(new[] { "Minor", "Major", "Medium" }, new[] { new OfficeSeries("Value", new[] { 1d, 6d, 3d }) }),
                    new ExcelChartOptions { UseClassicChart = true, Column = 10 });
                Assert.True(pareto.TryGetChartData(out OfficeChartData paretoData));
                Assert.Equal(new[] { "Major", "Medium", "Minor" }, paretoData.Categories);
                Assert.Equal(new[] { 0.6d, 0.9d, 1d }, paretoData.Series[1].Values);
                Assert.Equal(OfficeChartType.Line, paretoData.Series[1].ChartType);
                Assert.Equal(OfficeChartAxisGroup.Secondary, paretoData.Series[1].AxisGroup);

                ExcelChart funnel = sheet.AddChart(OfficeChartType.Funnel, new OfficeChartData(new[] { "Leads", "Qualified", "Won" }, new[] { new OfficeSeries("Value", new[] { 100.25d, 60.5d, 20.125d }) }),
                    new ExcelChartOptions { UseClassicChart = true, Row = 20 });
                Assert.Equal(OfficeChartType.BarStacked, funnel.ChartType);
                Assert.True(funnel.TryGetSnapshot(out ExcelChartInfo funnelInfo));
                Assert.Equal(new[] { 0d, 19.875d, 40.0625d }, funnelInfo.Data.Series[0].Values);
                Assert.Equal(new[] { 100.25d, 60.5d, 20.125d }, funnelInfo.Data.Series[1].Values);

                ExcelChart waterfall = sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "Start", "Growth", "Cost" }, new[] { new OfficeSeries("Value", new[] { 100.25d, 40.5d, -30.1d }) }),
                    new ExcelChartOptions { UseClassicChart = true, Row = 20, Column = 10 });
                Assert.Equal(OfficeChartType.ColumnStacked, waterfall.ChartType);
                Assert.True(waterfall.TryGetSnapshot(out ExcelChartInfo waterfallInfo));
                Assert.Equal(new[] { "Start", "Growth", "Cost", "Total" }, waterfallInfo.Data.Categories);
                Assert.Equal(new[] { 0d, 100.25d, 110.65d, 0d }, waterfallInfo.Data.Series[0].Values);
                Assert.Equal(new[] { 100.25d, 40.5d, 0d, 0d }, waterfallInfo.Data.Series[1].Values);
                Assert.Equal(new[] { 0d, 0d, 30.1d, 0d }, waterfallInfo.Data.Series[2].Values);
                Assert.Equal(new[] { 0d, 0d, 0d, 110.65d }, waterfallInfo.Data.Series[3].Values);
                Assert.Throws<NotSupportedException>(() => waterfall.UpdateData(new OfficeChartData(new[] { "Start", "End" }, new[] { new OfficeSeries("Value", new[] { 1d, 1d }) { Totals = new[] { 1 } } })));

                document.Save();
            }

            using (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument spreadsheet =
                DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, false)) {
                C.BarChart waterfallChart = spreadsheet.WorkbookPart!.WorksheetParts
                    .Where(part => part.DrawingsPart != null)
                    .SelectMany(part => part.DrawingsPart!.ChartParts)
                    .SelectMany(part => part.ChartSpace.Descendants<C.BarChart>())
                    .Single(chart => chart.Elements<C.BarChartSeries>().Count() == 4);
                C.BarChartSeries[] waterfallSeries = waterfallChart.Elements<C.BarChartSeries>().ToArray();
                Assert.Null(waterfallSeries[0].GetFirstChild<C.DataLabels>());
                Assert.Equal(new uint[] { 0, 1 }, waterfallSeries[1].GetFirstChild<C.DataLabels>()!
                    .Elements<C.DataLabel>().Select(label => label.Index!.Val!.Value));
                Assert.All(waterfallSeries[1].GetFirstChild<C.DataLabels>()!.Elements<C.DataLabel>(), label =>
                    Assert.Equal("+#,##0.00", label.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value));
                Assert.Equal(new uint[] { 2 }, waterfallSeries[2].GetFirstChild<C.DataLabels>()!
                    .Elements<C.DataLabel>().Select(label => label.Index!.Val!.Value));
                Assert.Equal("-#,##0.00", waterfallSeries[2].GetFirstChild<C.DataLabels>()!
                    .GetFirstChild<C.DataLabel>()!.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                Assert.Equal(new uint[] { 3 }, waterfallSeries[3].GetFirstChild<C.DataLabels>()!
                    .Elements<C.DataLabel>().Select(label => label.Index!.Val!.Value));
                Assert.Equal("#,##0.00", waterfallSeries[3].GetFirstChild<C.DataLabels>()!
                    .GetFirstChild<C.DataLabel>()!.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);

                C.BarChart funnelChart = spreadsheet.WorkbookPart!.WorksheetParts
                    .Where(part => part.DrawingsPart != null)
                    .SelectMany(part => part.DrawingsPart!.ChartParts)
                    .SelectMany(part => part.ChartSpace.Descendants<C.BarChart>())
                    .Single(chart => chart.Elements<C.BarChartSeries>().Count() == 3);
                Assert.Equal("#,##0.000", funnelChart.Elements<C.BarChartSeries>().ElementAt(1)
                    .GetFirstChild<C.DataLabels>()?.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Equal(4, document["Dashboard"].Charts.Count());
                var validationErrors = document.ValidateDocument();
                Assert.True(validationErrors.Count == 0, string.Join(Environment.NewLine, validationErrors));
            }
        }

        [Fact]
        public void Test_ModernChartRecipes_RejectInvalidStatisticalInputs() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernChartRecipes.Invalid.xlsx");

            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Dashboard");

            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 1d, double.NaN }) }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { -double.MaxValue, double.MaxValue }) }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 0d, double.Epsilon }) }), new ExcelChartOptions { UseClassicChart = true, Histogram = { BinCount = 2 } }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 1e16d, 10000000000000002d }) }), new ExcelChartOptions { UseClassicChart = true, Histogram = { BinWidth = 1d } }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 1d, 2d }) }), new ExcelChartOptions { UseClassicChart = true, Histogram = { BinCount = 2, BinWidth = 1 } }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Pareto, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Value", new[] { 0d, 0d }) }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Pareto, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Value", new[] { double.MaxValue, double.MaxValue }) }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Funnel, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Value", new[] { -1d }) }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Value", new[] { -1d }) }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Value", new[] { double.MaxValue, double.MaxValue }) }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Value", new[] { 1e16d, -10000000000000002d }) }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 1d, 2d }) }), new ExcelChartOptions { UseClassicChart = true, Width = OfficeLength.Pixels(-1) }));
            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.AddChart(OfficeChartType.Pareto, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Value", new[] { 1d }) }), new ExcelChartOptions { UseClassicChart = true, Height = OfficeLength.Pixels(0) }));
            Assert.Single(document.Sheets);

            ExcelChart wideBinHistogram = sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 0d, double.Epsilon }) }),
                new ExcelChartOptions { UseClassicChart = true, Histogram = { BinWidth = double.MaxValue } });
            Assert.True(wideBinHistogram.TryGetChartData(out OfficeChartData wideBinData));
            Assert.Single(wideBinData.Categories);
            Assert.Equal(2d, Assert.Single(wideBinData.Series).Values.Single());

            ExcelChart tinyRangeHistogram = sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 0d, 1e-11d }) }),
                new ExcelChartOptions { UseClassicChart = true, Column = 10, Histogram = { BinCount = 2 } });
            Assert.True(tinyRangeHistogram.TryGetChartData(out OfficeChartData tinyRangeData));
            Assert.Equal(2, tinyRangeData.Categories.Count);
            Assert.Equal(2, tinyRangeData.Categories.Distinct(StringComparer.Ordinal).Count());
            Assert.DoesNotContain("0 – 0", tinyRangeData.Categories);

            ExcelChart decimalWidthHistogram = sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 0d, 2.1d }) }),
                new ExcelChartOptions { UseClassicChart = true, Column = 20, Histogram = { BinWidth = 0.3d } });
            Assert.True(decimalWidthHistogram.TryGetChartData(out OfficeChartData decimalWidthData));
            Assert.Equal(7, decimalWidthData.Categories.Count);
            Assert.Equal(7, decimalWidthData.Categories.Distinct(StringComparer.Ordinal).Count());
            Assert.Equal(2d, decimalWidthData.Series.Single().Values.Sum());

            ExcelChart roundingSafeWaterfall = sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "Start", "First", "Second" }, new[] { new OfficeSeries("Value", new[] { 0.3d, -0.1d, -0.2d }) }),
                new ExcelChartOptions { UseClassicChart = true, Row = 10 });
            Assert.True(roundingSafeWaterfall.TryGetChartData(out OfficeChartData roundingSafeData));
            Assert.Equal(0d, roundingSafeData.Series[3].Values.Last());

            ExcelChart noTotalWaterfall = sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "Start", "Cost" }, new[] { new OfficeSeries("Value", new[] { 2d, -1d }) }),
                new ExcelChartOptions { UseClassicChart = true, Row = 10, Column = 10, Waterfall = { IncludeTotal = false } });
            Assert.True(noTotalWaterfall.TryGetChartData(out OfficeChartData noTotalData));
            Assert.Equal(3, noTotalData.Series.Count);
        }

        [Theory]
        [InlineData(new[] { 120D, -40D }, "#,##0", "#,##0")]
        // Steps of a small axis can have decimals.
        [InlineData(new[] { 2D, 1D }, "#,##0", "General")]
        // Sums such as 0.30000000000000004 add no decimals.
        [InlineData(new[] { 0.1D, 0.2D, 0.30000000000000004D }, "#,##0.0", "General")]
        [InlineData(new[] { 1000D, 1D / 3D }, "#,##0.0000", "#,##0")]
        [InlineData(new[] { 0.000012D, 0.00001D }, "#,##0.000000", "General")]
        // Decimals stay beside very large values.
        [InlineData(new[] { 1E12D, 0.25D }, "#,##0.00", "#,##0")]
        public void Test_WaterfallChart_NumberFormatsFollowTheValues(double[] changes, string labels, string axis) {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Waterfall").AddChart(OfficeChartType.Waterfall, new OfficeChartData(changes.Select((_, index) => "C" + index).ToArray(),
                new[] { new OfficeSeries("Value", changes) }), new ExcelChartOptions { UseClassicChart = true, Row = 1, Column = 5 });
            using SpreadsheetDocument saved = SpreadsheetDocument.Open(new MemoryStream(document.ToBytes()), false);
            C.ChartSpace chart = saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!;

            Assert.Equal(axis, chart.Descendants<C.ValueAxis>().Single().NumberingFormat!.FormatCode!.Value);
            Assert.All(chart.Descendants<C.DataLabel>(), label => Assert.Equal(labels, label.GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value!.TrimStart('+', '-')));
            Assert.Contains(chart.Descendants<C.DataLabel>(), label => label.GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value == "+" + labels);
        }

        [Fact]
        public void Test_ClassicChartLabels_ShowValuesBelowTwelveDecimalsWithAnExponent() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelChart chart = document.AddSheet("Funnel").AddChart(OfficeChartType.Funnel, new OfficeChartData(new[] { "A", "B" },
                new[] { new OfficeSeries("Value", new[] { 2D, 1E-13D }) }), new ExcelChartOptions { UseClassicChart = true, Row = 1, Column = 5 });
            using SpreadsheetDocument saved = SpreadsheetDocument.Open(new MemoryStream(document.ToBytes()), false);
            string format = saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!
                .Descendants<C.DataLabels>().Select(labels => labels.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value).Single(code => code != null)!;

            Assert.Equal("[=0]0;[<0.0000000001]0.00E+00;#,##0", format);
            Assert.Contains(">1.00E-13<", System.Text.Encoding.UTF8.GetString(chart.ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes));
        }

#if EXCEL_PERFORMANCE_EVIDENCE
        [Trait("Category", "Performance")]
        [Trait("Category", "ExcelPerformanceEvidence")]
#endif
        [Fact]
        public void Test_WaterfallChart_BatchesLargePointLabelSets() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernChartRecipes.LargeWaterfall.xlsx");
#if EXCEL_PERFORMANCE_EVIDENCE
            const int pointCount = 2_000;
#else
            const int pointCount = 4;
#endif
            string[] categories = Enumerable.Range(0, pointCount).Select(index => "P" + index).ToArray();
            double[] changes = Enumerable.Range(0, pointCount).Select(index => index % 2 == 0 ? 1D : -1D).ToArray();

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Waterfall");
#if EXCEL_PERFORMANCE_EVIDENCE
                var stopwatch = System.Diagnostics.Stopwatch.StartNew();
#endif
                sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(categories, new[] { new OfficeSeries("Value", changes) }), new ExcelChartOptions { UseClassicChart = true });
#if EXCEL_PERFORMANCE_EVIDENCE
                stopwatch.Stop();
#endif
#if EXCEL_PERFORMANCE_EVIDENCE
                Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10), stopwatch.Elapsed.ToString());
#endif
                document.Save();
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
            C.BarChart chart = spreadsheet.WorkbookPart!.WorksheetParts
                .Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single()
                .ChartSpace.Descendants<C.BarChart>()
                .Single(candidate => candidate.Elements<C.BarChartSeries>().Count() == 4);
            Assert.Equal(pointCount / 2, chart.Elements<C.BarChartSeries>().ElementAt(1)
                .GetFirstChild<C.DataLabels>()!.Elements<C.DataLabel>().Count());
            Assert.Equal(pointCount / 2, chart.Elements<C.BarChartSeries>().ElementAt(2)
                .GetFirstChild<C.DataLabels>()!.Elements<C.DataLabel>().Count());
        }

        [Fact]
        public void Test_CalculatedCharts_ApplyKindOptionsAndSeriesColor() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Dashboard");
            var stages = new OfficeChartData(new[] { "Won", "Leads" },
                new[] { new OfficeSeries("Deals", new[] { 2d, 10d }) { Color = OfficeColor.Parse("112233") } });

            ExcelChart funnel = sheet.AddChart(OfficeChartType.Funnel, stages, new ExcelChartOptions { UseClassicChart = true, Funnel = { SortDescending = false } });
            ExcelChart waterfall = sheet.AddChart(OfficeChartType.Waterfall, stages, new ExcelChartOptions { UseClassicChart = true, Waterfall = { TotalLabel = "Closing" } });

            Assert.True(funnel.TryGetSnapshot(out ExcelChartInfo funnelInfo));
            Assert.Equal(new[] { "Won", "Leads" }, funnelInfo.Data.Categories);
            Assert.True(waterfall.TryGetSnapshot(out ExcelChartInfo waterfallInfo));
            Assert.Equal(new[] { "Won", "Leads", "Closing" }, waterfallInfo.Data.Categories);
            Assert.EndsWith("112233", funnelInfo.Data.Series[1].Color?.ToRgbHex());
            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.Pareto, new OfficeChartData(stages.Categories,
                new[] { stages.Series[0], stages.Series[0] }), new ExcelChartOptions { UseClassicChart = true }));

            foreach (OfficeChartType type in new[] { OfficeChartType.Histogram, OfficeChartType.Pareto }) {
                Assert.True(sheet.AddChart(type, stages, new ExcelChartOptions { UseClassicChart = true }).TryGetSnapshot(out ExcelChartInfo info));
                Assert.EndsWith("112233", info.Data.Series[0].Color?.ToRgbHex());
            }
        }

        [Theory]
        [InlineData(OfficeChartType.Funnel, 3)]
        [InlineData(OfficeChartType.Pareto, 2)]
        [InlineData(OfficeChartType.Waterfall, 4)]
        public void Test_CalculatedCharts_HideTheLegendEntriesOfAHiddenSeries(OfficeChartType type, int seriesCount) {
            using var stream = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create(new MemoryStream())) {
                document.AddSheet("Dashboard").AddChart(type, new OfficeChartData(new[] { "Won", "Leads" },
                    new[] { new OfficeSeries("Deals", new[] { 2d, 10d }) { ShowMarkers = true, ShowInLegend = false } }), new ExcelChartOptions { UseClassicChart = true });
                document.Save(stream);
            }
            stream.Position = 0;
            using DocumentFormat.OpenXml.Packaging.SpreadsheetDocument saved = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(stream, false);
            C.Legend legend = saved.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.Legend>().Single();
            Assert.Equal(Enumerable.Range(0, seriesCount).Select(index => (uint)index),
                legend.Elements<C.LegendEntry>().Where(entry => entry.GetFirstChild<C.Delete>()?.Val?.Value == true).Select(entry => entry.Index!.Val!.Value));
        }

        [Fact]
        public void Test_CalculatedCharts_RejectSeriesSettingsTheyCannotDraw() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Dashboard");
            Assert.Throws<NotSupportedException>(() => sheet.AddChart(OfficeChartType.Funnel,
                new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("S", new[] { 1d }) {
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }), new ExcelChartOptions { UseClassicChart = true }));
            Assert.Throws<NotSupportedException>(() => sheet.AddChart(OfficeChartType.Funnel,
                new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("S", new[] { 1d }) { ShowMarkers = true, ChartType = OfficeChartType.Line } }), new ExcelChartOptions { UseClassicChart = true }));
            foreach (OfficeChartType type in new[] { OfficeChartType.Funnel, OfficeChartType.Pareto, OfficeChartType.Histogram, OfficeChartType.Waterfall }) {
                Assert.Throws<NotSupportedException>(() => sheet.AddChart(type,
                    new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("S", new[] { 1d }) {
                        PointExplosions = new[] { 10 }
                    } }), new ExcelChartOptions { UseClassicChart = true }));
            }
            Assert.Empty(sheet.Charts);
        }

        [Fact]
        public void Test_SetSeriesNoFill_NormalizesLoadedOutlineFillChoice() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernChartRecipes.NoFill.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Dashboard");
                var data = new OfficeChartData(
                    new[] { "A", "B" },
                    new[] { new OfficeSeries("Value", new[] { 1d, 2d }) { Color = OfficeColor.Parse("4F46E5") } });
                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(500), Height = OfficeLength.Pixels(300), Title = "Loaded outline" })
                    .SetSeriesNoFill(0, noLine: false);
                document.Save();
            }

            using (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument spreadsheet =
                DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, true)) {
                DocumentFormat.OpenXml.Packaging.ChartPart chartPart = spreadsheet.WorkbookPart!.WorksheetParts
                    .Single(part => part.DrawingsPart != null)
                    .DrawingsPart!
                    .ChartParts
                    .Single();
                C.BarChartSeries series = chartPart.ChartSpace
                    .Descendants<C.BarChartSeries>()
                    .Single();
                C.ChartShapeProperties properties = series.GetFirstChild<C.ChartShapeProperties>()!;
                properties.Append(new A.BlipFill());
                properties.Append(new A.GroupFill());
                properties.GetFirstChild<A.Outline>()?.Remove();
                properties.Append(new A.Outline(
                    new A.GradientFill(),
                    new A.PatternFill(),
                    new A.PresetDash { Val = A.PresetLineDashValues.Dash }));
                chartPart.ChartSpace.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                Assert.Single(document["Dashboard"].Charts).SetSeriesNoFill(0);
                document.Save();
            }

            using (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument spreadsheet =
                DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, false)) {
                A.Outline outline = spreadsheet.WorkbookPart!.WorksheetParts
                    .Single(part => part.DrawingsPart != null)
                    .DrawingsPart!
                    .ChartParts
                    .Single()
                    .ChartSpace
                    .Descendants<C.BarChartSeries>()
                    .Single()
                    .GetFirstChild<C.ChartShapeProperties>()!
                    .GetFirstChild<A.Outline>()!;
                Assert.Single(outline.Elements<A.NoFill>());
                Assert.Empty(outline.Elements<A.SolidFill>());
                Assert.Empty(outline.Elements<A.GradientFill>());
                Assert.Empty(outline.Elements<A.PatternFill>());
                Assert.IsType<A.NoFill>(outline.FirstChild);
                C.ChartShapeProperties properties = Assert.IsType<C.ChartShapeProperties>(outline.Parent);
                Assert.Empty(properties.Elements<A.BlipFill>());
                Assert.Empty(properties.Elements<A.GroupFill>());
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_SetSeriesNoFill_InsertsMissingOutlineBeforeEffects() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernChartRecipes.NoFillEffects.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Dashboard");
                var data = new OfficeChartData(
                    new[] { "A", "B" },
                    new[] { new OfficeSeries("Value", new[] { 1d, 2d }) { Color = OfficeColor.Parse("4F46E5") } });
                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(500), Height = OfficeLength.Pixels(300), Title = "Effect ordering" })
                    .SetSeriesNoFill(0, noLine: false);
                document.Save();
            }

            using (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument spreadsheet =
                DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, true)) {
                C.ChartShapeProperties properties = spreadsheet.WorkbookPart!.WorksheetParts
                    .Single(part => part.DrawingsPart != null)
                    .DrawingsPart!
                    .ChartParts
                    .Single()
                    .ChartSpace
                    .Descendants<C.BarChartSeries>()
                    .Single()
                    .GetFirstChild<C.ChartShapeProperties>()!;
                properties.GetFirstChild<A.Outline>()?.Remove();
                properties.Append(new A.EffectList());
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                Assert.Single(document["Dashboard"].Charts).SetSeriesNoFill(0);
                document.Save();
            }

            using (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument spreadsheet =
                DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, false)) {
                C.ChartShapeProperties properties = spreadsheet.WorkbookPart!.WorksheetParts
                    .Single(part => part.DrawingsPart != null)
                    .DrawingsPart!
                    .ChartParts
                    .Single()
                    .ChartSpace
                    .Descendants<C.BarChartSeries>()
                    .Single()
                    .GetFirstChild<C.ChartShapeProperties>()!;
                A.Outline outline = Assert.IsType<A.Outline>(properties.GetFirstChild<A.Outline>());
                A.EffectList effects = Assert.IsType<A.EffectList>(properties.GetFirstChild<A.EffectList>());
                Assert.True(properties.ChildElements.ToList().IndexOf(outline) < properties.ChildElements.ToList().IndexOf(effects));
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_SetSeriesLineColor_NormalizesLineFillAndInsertsOutlineBeforeEffects() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernChartRecipes.LineFill.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Dashboard");
                var data = new OfficeChartData(
                    new[] { "A", "B" },
                    new[] {
                        new OfficeSeries("First", new[] { 1d, 2d }) { Color = OfficeColor.Parse("4F46E5") },
                        new OfficeSeries("Second", new[] { 2d, 3d }) { Color = OfficeColor.Parse("16A34A") }
                    });
                ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(500), Height = OfficeLength.Pixels(300), Title = "Line normalization" });
                chart.SetSeriesNoFill(0).SetSeriesLineColor(0, OfficeColor.Parse("DC2626"), OfficeLength.Points(1.5d));
                chart.SetSeriesLineColor(1, OfficeColor.Parse("16A34A"));
                document.Save();
            }

            using (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument spreadsheet =
                DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, true)) {
                C.BarChartSeries secondSeries = spreadsheet.WorkbookPart!.WorksheetParts
                    .Single(part => part.DrawingsPart != null)
                    .DrawingsPart!
                    .ChartParts
                    .Single()
                    .ChartSpace
                    .Descendants<C.BarChartSeries>()
                    .ElementAt(1);
                C.ChartShapeProperties properties = secondSeries.GetFirstChild<C.ChartShapeProperties>()!;
                properties.GetFirstChild<A.Outline>()?.Remove();
                properties.Append(new A.EffectList());
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                Assert.Single(document["Dashboard"].Charts).SetSeriesLineColor(1, OfficeColor.Parse("2563EB"));
                document.Save();
            }

            using (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument spreadsheet =
                DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, false)) {
                C.BarChartSeries[] series = spreadsheet.WorkbookPart!.WorksheetParts
                    .Single(part => part.DrawingsPart != null)
                    .DrawingsPart!
                    .ChartParts
                    .Single()
                    .ChartSpace
                    .Descendants<C.BarChartSeries>()
                    .ToArray();
                A.Outline firstOutline = Assert.IsType<A.Outline>(series[0].GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>());
                Assert.Single(firstOutline.Elements<A.SolidFill>());
                Assert.Empty(firstOutline.Elements<A.NoFill>());
                Assert.Empty(firstOutline.Elements<A.GradientFill>());
                Assert.Empty(firstOutline.Elements<A.PatternFill>());

                C.ChartShapeProperties secondProperties = series[1].GetFirstChild<C.ChartShapeProperties>()!;
                A.Outline secondOutline = Assert.IsType<A.Outline>(secondProperties.GetFirstChild<A.Outline>());
                A.EffectList effects = Assert.IsType<A.EffectList>(secondProperties.GetFirstChild<A.EffectList>());
                Assert.True(secondProperties.ChildElements.ToList().IndexOf(secondOutline) < secondProperties.ChildElements.ToList().IndexOf(effects));
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }
    }
}
