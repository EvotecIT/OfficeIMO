using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests {
    public class PowerPointSharedChartAuthoring {
        [Theory]
        [InlineData(OfficeChartType.Line)]
        [InlineData(OfficeChartType.Scatter)]
        public void UpdatingDataKeepsNativeMarkerShapeWhenNotSpecified(OfficeChartType kind) {
            using var presentation = PowerPointDocument.Create(new MemoryStream());
            double[]? xValues = kind == OfficeChartType.Scatter ? new[] { 1d } : null;
            var chart = presentation.AddSlide().AddChart(kind, new OfficeChartData(new[] { "A" }, new[] {
                new OfficeSeries("Values", new[] { 2d }) { XValues = xValues } }));
            chart.SetSeriesMarker(0, OfficeChartMarkerShape.Diamond, size: OfficeLength.Points(9));

            chart.UpdateData(new OfficeChartData(new[] { "A" }, new[] {
                new OfficeSeries("Values", new[] { 3d }) { XValues = xValues } }));

            var series = PowerPointPackageFixture.ReadChartSpace(chart).Descendants()
                .OfType<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(item => item.LocalName == "ser");
            Assert.Equal(C.MarkerStyleValues.Diamond, series.GetFirstChild<C.Marker>()!.Symbol!.Val!.Value);
        }

        [Theory]
        [InlineData(OfficeChartType.Line)]
        [InlineData(OfficeChartType.Scatter)]
        public void UpdatingDataKeepsAHiddenLineUntilItIsAskedFor(OfficeChartType kind) {
            using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(kind, Data(new OfficeSeries("Series", new double[] { 3, 1 }) { ConnectLine = false }));

            chart.UpdateData(Data(new OfficeSeries("Series", new double[] { 4, 2 })));
            Assert.False(ConnectsPoints());

            chart.UpdateData(Data(new OfficeSeries("Series", new double[] { 4, 2 }) { ConnectLine = true }));
            Assert.True(ConnectsPoints());

            static OfficeChartData Data(OfficeSeries series) => new(new[] { "1", "2" }, new[] { series });
            bool ConnectsPoints() {
                Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
                return Assert.Single(snapshot!.Data.Series).ConnectLine;
            }
        }

        [Fact]
        public void SharedChartContract_AuthorsSupportedKindsAsValidNativeCharts() {
            string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
            string summaryPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".txt");
            OfficeChartType[] kinds = PowerPointSharedChartCases.Kinds.ToArray();
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(output)) {
                    presentation.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
                    foreach (OfficeChartType kind in kinds) {
                        PowerPointSlide slide = presentation.AddSlide();
                        OfficeChartData data = CreateData(kind);
                        PowerPointChart chart = slide.AddChart(kind, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Centimeters(1.5), Top = global::OfficeIMO.OfficeLength.Centimeters(1.5), Width = global::OfficeIMO.OfficeLength.Centimeters(22.4), Height = global::OfficeIMO.OfficeLength.Centimeters(10.5), AltText = kind + " performance chart", IncludeDataSummary = true });
                        chart.Name = kind + " Shared Chart";
                        Assert.Contains("Data summary:", chart.AltText);
                        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot), kind.ToString());
                        Assert.Equal(kind, snapshot.ChartType);
                        Assert.Equal(data.Categories, snapshot.Data.Categories);
                        if (kind == OfficeChartType.ColumnClustered) {
                            File.WriteAllText(summaryPath, chart.CreateDataSummary());
                        }
                    }

                    List<OfficeOpenXmlValidationError> errors = presentation.ValidateWithSchema();
                    Assert.True(errors.Count == 0, string.Join(Environment.NewLine,
                        errors.Select(error => error.Description)));
                    presentation.Save();
                }

                Assert.Contains("Category\tActual\tTarget", File.ReadAllText(summaryPath));
                using (PowerPointDocument reopened = PowerPointDocument.Load(output, new PowerPointLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                    Assert.Equal(kinds.Length, reopened.Slides.Count);
                    for (int index = 0; index < kinds.Length; index++) {
                        PowerPointChart chart = Assert.Single(reopened.Slides[index].Charts);
                        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
                        Assert.Equal(kinds[index], snapshot.ChartType);
                    }
                }
                using (PresentationDocument document = PresentationDocument.Open(output, false)) {
                    List<ChartPart> chartParts = document.PresentationPart!.SlideParts
                        .SelectMany(part => part.ChartParts).ToList();
                    Assert.Equal(kinds.Length, chartParts.Count);
                    Assert.All(chartParts,
                        part => Assert.Single(part.GetPartsOfType<EmbeddedPackagePart>()));
                    EmbeddedPackagePart workbookPart = Assert.Single(document.PresentationPart.SlideParts.First()
                        .ChartParts.Single().GetPartsOfType<EmbeddedPackagePart>());
                    using SpreadsheetDocument workbook = SpreadsheetDocument.Open(workbookPart.GetStream(), false);
                    S.Cell actualValue = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet
                        .Descendants<S.Cell>().Single(cell => cell.CellReference?.Value == "B2");
                    Assert.Equal("28", actualValue.CellValue?.Text);
                }
            } finally {
                if (File.Exists(output)) File.Delete(output);
                if (File.Exists(summaryPath)) File.Delete(summaryPath);
            }
        }

        [Fact]
        public void SharedChartContract_AuthorsComboChartWithSecondaryAxisAndSeriesKinds() {
            string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
            OfficeChartData data = CreateComboData();
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(output)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Centimeters(1.5), Top = global::OfficeIMO.OfficeLength.Centimeters(1.5), Width = global::OfficeIMO.OfficeLength.Centimeters(22), Height = global::OfficeIMO.OfficeLength.Centimeters(10), AltText = "Revenue columns with margin line on a secondary axis", IncludeDataSummary = true });
                    Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
                    Assert.Equal(2, snapshot.Data.Series.Count);
                    Assert.Equal(OfficeChartType.ColumnClustered, snapshot.Data.Series[0].ChartType);
                    Assert.Equal(OfficeChartType.Line, snapshot.Data.Series[1].ChartType);
                    Assert.Equal(OfficeChartAxisGroup.Primary, snapshot.Data.Series[0].AxisGroup);
                    Assert.Equal(OfficeChartAxisGroup.Secondary, snapshot.Data.Series[1].AxisGroup);
                    Assert.Contains("Revenue", chart.CreateDataSummary());
                    List<OfficeOpenXmlValidationError> errors = presentation.ValidateWithSchema();
                    Assert.True(errors.Count == 0, string.Join(Environment.NewLine,
                        errors.Select(error => error.Description)));
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(output, false)) {
                    ChartPart chartPart = Assert.Single(document.PresentationPart!.SlideParts
                        .SelectMany(part => part.ChartParts));
                    C.PlotArea plotArea = chartPart.ChartSpace!.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!;
                    Assert.Single(plotArea.Elements<C.BarChart>());
                    Assert.Single(plotArea.Elements<C.LineChart>());
                    Assert.Equal(2, plotArea.Elements<C.CategoryAxis>().Count());
                    Assert.Equal(2, plotArea.Elements<C.ValueAxis>().Count());
                    Assert.Contains(plotArea.Elements<C.ValueAxis>(), axis =>
                        axis.AxisPosition?.Val?.Value == AxisPositionValues.Right);
                }
            } finally {
                if (File.Exists(output)) File.Delete(output);
            }
        }

        [Fact]
        public void SharedChartContract_PreservesHiddenLegendSeriesInValidNativeChartAndSnapshot() {
            var data = new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Visible", new[] { 12D, 18D }) {
                    ShowMarkers = false,
                    ShowInLegend = true
                },
                new OfficeSeries("Threshold", new[] { 15D, 15D }) {
                    ShowMarkers = false,
                    ShowInLegend = false
                }
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream, new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, data);

            C.Legend legend = PowerPointPackageFixture.ReadChartSpace(Assert.Single(slide.Charts)).GetFirstChild<C.Chart>()!
                .GetFirstChild<C.Legend>()!;
            Assert.IsType<C.LegendPosition>(legend.ChildElements[0]);
            C.LegendEntry entry = Assert.IsType<C.LegendEntry>(legend.ChildElements[1]);
            Assert.Equal(1U, entry.Index!.Val!.Value);
            Assert.True(entry.GetFirstChild<C.Delete>()!.Val!.Value);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.True(snapshot.Data.Series[0].ShowInLegend);
            Assert.False(snapshot.Data.Series[1].ShowInLegend);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_RebuildsRadarDataAndLegendMetadataWithoutLosingTitle() {
            var initial = new OfficeChartData(new[] { "Q1", "Q2", "Q3" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 12D, 14D }),
                new OfficeSeries("Target", new[] { 11D, 13D, 15D })
            });
            var updated = new OfficeChartData(new[] { "Q1", "Q2", "Q3" }, new[] {
                new OfficeSeries("Actual", new[] { 20D, 22D, 24D }) {
                    ShowMarkers = true,
                    ShowInLegend = true
                },
                new OfficeSeries("Target", new[] { 21D, 23D, 25D }) {
                    ShowMarkers = true,
                    ShowInLegend = false
                }
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.Radar, initial).Title("Radar update");

            chart.UpdateData(updated);

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(OfficeChartType.Radar, snapshot.ChartType);
            Assert.Equal("Radar update", snapshot.Title);
            Assert.Equal(new[] { 20D, 22D, 24D }, snapshot.Data.Series[0].Values);
            Assert.False(snapshot.Data.Series[1].ShowInLegend);
            C.PlotArea plotArea = PowerPointPackageFixture.ReadChartSpace(Assert.Single(slide.Charts))
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
            Assert.Equal(2, Assert.Single(plotArea.Elements<C.RadarChart>())
                .Elements<C.RadarChartSeries>().Count());
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_RebuildsEveryComboLayerAndSecondaryAxisSeries() {
            var updated = new OfficeChartData(new[] { "Q1", "Q2", "Q3", "Q4" }, new[] {
                new OfficeSeries("Revenue", new[] { 210D, 230D, 250D, 280D }) {
                    Color = OfficeColor.Parse("#0B7FAB"),
                    ShowMarkers = false,
                    ChartType = OfficeChartType.ColumnClustered
                },
                new OfficeSeries("Margin", new[] { 31D, 34D, 37D, 40D }) {
                    Color = OfficeColor.Parse("#E85D04"),
                    ShowMarkers = true,
                    ShowInLegend = false,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, CreateComboData());

            chart.UpdateData(updated);

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(new[] { 210D, 230D, 250D, 280D }, snapshot.Data.Series[0].Values);
            Assert.Equal(new[] { 31D, 34D, 37D, 40D }, snapshot.Data.Series[1].Values);
            Assert.Equal(OfficeChartType.Line, snapshot.Data.Series[1].ChartType);
            Assert.Equal(OfficeChartAxisGroup.Secondary, snapshot.Data.Series[1].AxisGroup);
            Assert.False(snapshot.Data.Series[1].ShowInLegend);
            C.PlotArea plotArea = PowerPointPackageFixture.ReadChartSpace(Assert.Single(slide.Charts))
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
            Assert.Single(plotArea.Elements<C.BarChart>());
            Assert.Single(plotArea.Elements<C.LineChart>());
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_PreservesAxisCustomization() {
            OfficeChartData initial = CreateData(OfficeChartType.ColumnClustered);
            var updated = new OfficeChartData(initial.Categories, new[] {
                new OfficeSeries("Revenue", new[] { 40D, 45D, 52D, 61D }),
                new OfficeSeries("Margin", new[] { 20D, 23D, 27D, 31D })
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, initial)
                .CategoryAxisTitle("Quarter")
                .ValueAxisTitle("Revenue")
                .ValueAxisNumberFormat("$#,##0")
                .ValueAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.Parse("D9E2F3"));

            chart.UpdateData(updated);

            C.PlotArea plotArea = PowerPointPackageFixture.ReadChartSpace(Assert.Single(slide.Charts))
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
            C.CategoryAxis categoryAxis = Assert.Single(plotArea.Elements<C.CategoryAxis>());
            C.ValueAxis valueAxis = Assert.Single(plotArea.Elements<C.ValueAxis>());
            Assert.Equal("Quarter", string.Concat(categoryAxis.Descendants<A.Text>().Select(text => text.Text)));
            Assert.Equal("Revenue", string.Concat(valueAxis.Descendants<A.Text>().Select(text => text.Text)));
            Assert.Equal("$#,##0", valueAxis.GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value);
            Assert.NotNull(valueAxis.GetFirstChild<C.MajorGridlines>());
            Assert.NotNull(valueAxis.GetFirstChild<C.MinorGridlines>());
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_PreservesHiddenLegend() {
            OfficeChartData initial = CreateData(OfficeChartType.ColumnClustered);
            var updated = new OfficeChartData(initial.Categories, new[] {
                new OfficeSeries("Revenue", new[] { 40D, 45D, 52D, 61D })
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, initial)
                .HideLegend();

            chart.UpdateData(updated);

            C.Chart nativeChart = PowerPointPackageFixture.ReadChartSpace(Assert.Single(slide.Charts))
                .GetFirstChild<C.Chart>()!;
            Assert.Null(nativeChart.GetFirstChild<C.Legend>());
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_PreservesCompatibleChartAndSeriesFormatting() {
            OfficeChartData initial = CreateData(OfficeChartType.Line);
            var updated = new OfficeChartData(initial.Categories, new[] {
                new OfficeSeries("Actual", new[] { 31D, 47D, 64D, 76D }),
                new OfficeSeries("Target", new[] { 36D, 52D, 68D, 83D })
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.Line, initial)
                .DataLabels(showValue: true)
                .SetSeriesDataLabels(0, showValue: true, numberFormat: "0.0")
                .SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear, displayRSquared: true));

            chart.UpdateData(updated);

            C.LineChart lineChart = Assert.Single(PowerPointPackageFixture.ReadChartSpace(Assert.Single(slide.Charts))
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!.Elements<C.LineChart>());
            Assert.True(lineChart.GetFirstChild<C.DataLabels>()!
                .GetFirstChild<C.ShowValue>()!.Val!.Value);
            C.LineChartSeries firstSeries = lineChart.Elements<C.LineChartSeries>().First();
            Assert.Equal("0.0", firstSeries.GetFirstChild<C.DataLabels>()!
                .GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value);
            Assert.NotNull(firstSeries.GetFirstChild<C.Trendline>());
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_RegeneratesAxesWhenOrientationChanges() {
            OfficeChartData initial = CreateData(OfficeChartType.ColumnClustered);
            var updated = new OfficeChartData(initial.Categories, new[] {
                new OfficeSeries("Actual", new[] { 31D, 47D, 64D, 76D }) {
                    ShowMarkers = false,
                    ChartType = OfficeChartType.BarClustered
                },
                new OfficeSeries("Target", new[] { 36D, 52D, 68D, 83D }) {
                    ShowMarkers = false,
                    ChartType = OfficeChartType.BarClustered
                }
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, initial)
                .CategoryAxisTitle("Quarter")
                .ValueAxisTitle("Revenue");

            chart.UpdateData(updated);

            C.PlotArea plotArea = PowerPointPackageFixture.ReadChartSpace(Assert.Single(slide.Charts))
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
            Assert.Equal(C.BarDirectionValues.Bar,
                Assert.Single(plotArea.Elements<C.BarChart>()).BarDirection!.Val!.Value);
            Assert.Equal(C.AxisPositionValues.Left,
                Assert.Single(plotArea.Elements<C.CategoryAxis>()).AxisPosition!.Val!.Value);
            Assert.Equal(C.AxisPositionValues.Bottom,
                Assert.Single(plotArea.Elements<C.ValueAxis>()).AxisPosition!.Val!.Value);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_PreservesImportedDateAxisSemantics() {
            var initial = new OfficeChartData(new[] { "2026-01-01", "2026-02-01", "2026-03-01" }, new[] {
                new OfficeSeries("Revenue", new[] { 12D, 18D, 25D })
            });
            var updated = new OfficeChartData(initial.Categories, new[] {
                new OfficeSeries("Revenue", new[] { 15D, 22D, 31D })
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.Line, initial)
                .CategoryAxisTitle("Month");
            PowerPointPackageFixture.EditChartSpace(chart, space => {
                C.PlotArea plotArea = space.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.PlotArea>()!;
                C.DateAxis importedDateAxis = ReplaceWithDateAxis(plotArea,
                    Assert.Single(plotArea.Elements<C.CategoryAxis>()));
                importedDateAxis.NumberingFormat = new C.NumberingFormat {
                    FormatCode = "mmm-yy",
                    SourceLinked = false
                };
                importedDateAxis.AddChild(new C.BaseTimeUnit { Val = C.TimeUnitValues.Days }, true);
                importedDateAxis.AddChild(new C.MajorUnit { Val = 2D }, true);
                importedDateAxis.AddChild(new C.MajorTimeUnit { Val = C.TimeUnitValues.Months }, true);
            });

            chart.UpdateData(updated);

            C.PlotArea plotArea = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
            Assert.Empty(plotArea.Elements<C.CategoryAxis>());
            C.DateAxis dateAxis = Assert.Single(plotArea.Elements<C.DateAxis>());
            Assert.Equal("Month", string.Concat(dateAxis.Descendants<A.Text>().Select(text => text.Text)));
            Assert.Equal("mmm-yy", dateAxis.NumberingFormat!.FormatCode!.Value);
            Assert.Equal(C.TimeUnitValues.Days, dateAxis.GetFirstChild<C.BaseTimeUnit>()!.Val!.Value);
            Assert.Equal(2D, dateAxis.GetFirstChild<C.MajorUnit>()!.Val!.Value);
            Assert.Equal(C.TimeUnitValues.Months, dateAxis.GetFirstChild<C.MajorTimeUnit>()!.Val!.Value);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_RefreshesEveryImportedScatterLayer() {
            var initial = new OfficeChartData(new[] { "1", "2", "3" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 12D, 14D }) { XValues = new[] { 1D, 2D, 3D } },
                new OfficeSeries("Forecast", new[] { 11D, 13D, 15D }) { XValues = new[] { 1D, 2D, 3D } }
            });
            var updated = new OfficeChartData(initial.Categories, new[] {
                new OfficeSeries("Actual", new[] { 20D, 24D, 28D }) { XValues = new[] { 1D, 2D, 3D } },
                new OfficeSeries("Forecast", new[] { 21D, 25D, 29D }) { XValues = new[] { 1D, 2D, 3D } }
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.Scatter, initial);
            PowerPointPackageFixture.EditChartSpace(chart, space => {
                C.PlotArea plotArea = space.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.PlotArea>()!;
                C.ScatterChart firstLayer = Assert.Single(plotArea.Elements<C.ScatterChart>());
                var secondLayer = (C.ScatterChart)firstLayer.CloneNode(true);
                firstLayer.Elements<C.ScatterChartSeries>().Last().Remove();
                secondLayer.Elements<C.ScatterChartSeries>().First().Remove();
                plotArea.InsertAfter(secondLayer, firstLayer);
            });

            chart.UpdateData(updated);

            var plotArea = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!.PlotArea!;
            C.ScatterChart[] layers = plotArea.Elements<C.ScatterChart>().ToArray();
            Assert.Equal(2, layers.Length);
            Assert.Equal(0U, Assert.Single(layers[0].Elements<C.ScatterChartSeries>()).Index!.Val!.Value);
            Assert.Equal(1U, Assert.Single(layers[1].Elements<C.ScatterChartSeries>()).Index!.Val!.Value);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(2, snapshot.Data.Series.Count);
            Assert.Equal(new[] { 20D, 24D, 28D }, snapshot.Data.Series[0].Values);
            Assert.Equal(new[] { 21D, 25D, 29D }, snapshot.Data.Series[1].Values);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void SharedChartUpdate_RejectsUnsupportedNativeChartWithoutMutation() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream,
                new PowerPointCreateOptions());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered,
                CreateData(OfficeChartType.ColumnClustered));
            PowerPointPackageFixture.EditChartSpace(chart, space => {
                C.PlotArea plotArea = space.GetFirstChild<C.Chart>()!.PlotArea!;
                plotArea.ReplaceChild(new C.BubbleChart(), Assert.Single(plotArea.Elements<C.BarChart>()));
            });
            string originalPlotArea = PowerPointPackageFixture.ReadChartSpace(chart).OuterXml;

            Assert.Throws<NotSupportedException>(() => chart.UpdateData(
                CreateData(OfficeChartType.ColumnClustered)));

            Assert.Equal(originalPlotArea, PowerPointPackageFixture.ReadChartSpace(chart).OuterXml);
        }

        [Fact]
        public void SharedChartSnapshot_ClassifiesTopValueAxisAsSecondaryForHorizontalBars() {
            string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
            var data = new OfficeChartData(new[] { "North", "South" }, new[] {
                new OfficeSeries("Primary", new[] { 42D, 55D }) {
                    ShowMarkers = false,
                    ChartType = OfficeChartType.ColumnClustered
                },
                new OfficeSeries("Secondary", new[] { 4.2D, 5.5D }) {
                    ShowMarkers = false,
                    ChartType = OfficeChartType.ColumnClustered,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            });
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(output)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    slide.AddChart(OfficeChartType.ColumnClustered, data);
                    PowerPointPackageFixture.EditChartSpace(Assert.Single(slide.Charts), space => {
                        C.PlotArea plotArea = space.GetFirstChild<C.Chart>()!
                            .GetFirstChild<C.PlotArea>()!;
                        foreach (C.BarChart barChart in plotArea.Elements<C.BarChart>()) {
                            barChart.BarDirection!.Val = C.BarDirectionValues.Bar;
                        }
                        C.BarChart secondaryChart = plotArea.Elements<C.BarChart>().Last();
                        uint[] secondaryAxisIds = secondaryChart.Elements<C.AxisId>()
                            .Select(axis => axis.Val!.Value).ToArray();
                        plotArea.Elements<C.CategoryAxis>().Single(axis =>
                            axis.AxisId?.Val?.Value == secondaryAxisIds[0]).AxisPosition!.Val =
                            C.AxisPositionValues.Right;
                        plotArea.Elements<C.ValueAxis>().Single(axis =>
                            axis.AxisId?.Val?.Value == secondaryAxisIds[1]).AxisPosition!.Val =
                            C.AxisPositionValues.Top;
                    });
                    presentation.Save();
                }

                using PowerPointDocument reopened = PowerPointDocument.Load(output, new PowerPointLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
                PowerPointChart chart = Assert.Single(reopened.Slides[0].Charts);
                Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
                Assert.Equal(OfficeChartAxisGroup.Primary, snapshot.Data.Series[0].AxisGroup);
                Assert.Equal(OfficeChartAxisGroup.Secondary, snapshot.Data.Series[1].AxisGroup);
            } finally {
                if (File.Exists(output)) File.Delete(output);
            }
        }

        [Fact]
        public void SharedScatterChartUsesExplicitXValuesWithNonNumericLabels() {
            var data = new OfficeChartData(new[] { "Discovery", "Delivery" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 14D }) { XValues = new[] { 1.25D, 2.75D } }
            });
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream, new PowerPointCreateOptions());

            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Scatter, data);

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(new[] { 1.25D, 2.75D }, Assert.Single(snapshot.Data.Series).XValues);
        }

        [Fact]
        public void GeneratedChartSummaryCarriesAccessibilityMarker() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream, new PowerPointCreateOptions());
            PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, CreateData(OfficeChartType.ColumnClustered), new OfficeIMO.PowerPoint.PowerPointChartOptions { IncludeDataSummary = true });

            Assert.StartsWith("Data summary:", chart.AltText, StringComparison.Ordinal);
            OfficeAccessibilityReport report = presentation.InspectAccessibility();
            Assert.DoesNotContain(report.Findings,
                finding => finding.Code == "accessibility-chart-color-only-meaning");
        }

        [Fact]
        public void ScatterDataSummaryIncludesEveryExplicitPoint() {
            var data = new OfficeChartData(new[] { "First" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 20D, 30D }) { XValues = new[] { 1D, 2D, 3D } }
            });

            using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
            string summary = presentation.AddSlide().AddChart(OfficeChartType.Scatter, data).CreateDataSummary();

            Assert.Contains("Series\tX\tY", summary, StringComparison.Ordinal);
            Assert.Contains("Actual\t1\t10", summary, StringComparison.Ordinal);
            Assert.Contains("Actual\t2\t20", summary, StringComparison.Ordinal);
            Assert.Contains("Actual\t3\t30", summary, StringComparison.Ordinal);
        }

        [Fact]
        public void SharedChartContract_RejectsUnsupportedMixedAxesBeforeMutatingSlide() {
            var data = new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Bars", new[] { 1D, 2D }) {
                    ShowMarkers = false,
                    ChartType = OfficeChartType.BarClustered
                },
                new OfficeSeries("Line", new[] { 2D, 3D }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            });
            using PowerPointDocument presentation = PowerPointDocument.Create(Stream.Null);
            PowerPointSlide slide = presentation.AddSlide();

            Assert.Throws<NotSupportedException>(() =>
                slide.AddChart(OfficeChartType.BarClustered, data));
            Assert.Empty(slide.Charts);

            var mismatchedScatter = new OfficeChartData(new[] { "1", "2" }, new[] {
                new OfficeSeries("Observed", new[] { 2D, 4D }) {
                    XValues = new[] { 1D, 2D },
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Scatter
                }
            });
            Assert.Throws<NotSupportedException>(() =>
                slide.AddChart(OfficeChartType.ColumnClustered, mismatchedScatter));
            Assert.Empty(slide.Charts);
        }

        [Fact]
        public void SharedChartContract_DrivesPngSvgHtmlAndPdfFromAuthoredSnapshots() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220));
            foreach (OfficeChartType kind in new[] {
                         OfficeChartType.AreaStacked,
                         OfficeChartType.Radar,
                         OfficeChartType.BarStacked100
                     }) {
                PowerPointSlide slide = presentation.AddSlide();
                slide.AddChart(kind, CreateData(kind), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(300), Height = global::OfficeIMO.OfficeLength.Points(170), AltText = kind + " export proof", IncludeDataSummary = true });
                OfficeImageExportResult png = slide.ToImage();
                OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
                Assert.True(png.Bytes.Length > 100);
                Assert.Contains("<svg", System.Text.Encoding.UTF8.GetString(svg.Bytes),
                    StringComparison.Ordinal);
                Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
                Assert.DoesNotContain(svg.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            }
            PowerPointSlide comboSlide = presentation.AddSlide();
            comboSlide.AddChart(OfficeChartType.ColumnClustered, CreateComboData(), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(300), Height = global::OfficeIMO.OfficeLength.Points(170), AltText = "Combo export proof", IncludeDataSummary = true });
            OfficeImageExportResult comboPng = comboSlide.ToImage();
            OfficeImageExportResult comboSvg = comboSlide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            Assert.DoesNotContain(comboPng.Diagnostics,
                diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.DoesNotContain(comboSvg.Diagnostics,
                diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);

            string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
                ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
            });
            byte[] pdf = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

            Assert.Contains("StackedArea", html, StringComparison.Ordinal);
            Assert.Contains("Radar", html, StringComparison.Ordinal);
            Assert.True(pdf.Length > 500);
        }

        private static OfficeChartData CreateData(OfficeChartType kind) {
            if (kind == OfficeChartType.Bubble) {
                return new OfficeChartData(new[] { "1", "2", "3", "4" }, new[] {
                    OfficeSeries.CreateBubble("Portfolio",
                        new[] { 1D, 2D, 3D, 4D },
                        new[] { 2D, 4D, 3D, 5D },
                        new[] { 12D, 28D, 18D, 42D },
                        OfficeColor.Parse("#0B7FAB"))
                });
            }
            if (kind == OfficeChartType.Scatter) {
                return new OfficeChartData(new[] { "1", "2", "3", "4" }, new[] {
                    new OfficeSeries("Observed", new[] { 2D, 4D, 3D, 5D }) {
                        XValues = new[] { 1D, 2D, 3D, 4D },
                        Color = OfficeColor.Parse("#0B7FAB")
                    }
                });
            }
            if (kind == OfficeChartType.Pie || kind == OfficeChartType.Doughnut) {
                return new OfficeChartData(new[] { "Services", "Licenses", "Support" }, new[] {
                    new OfficeSeries("Share", new[] { 55D, 30D, 15D }) {
                        Color = OfficeColor.Parse("#0B7FAB"),
                        PointColors = new OfficeColor?[] {
                            OfficeColor.Parse("#0B7FAB"), OfficeColor.Parse("#4CAF50"), OfficeColor.Parse("#E85D04")
                        }
                    }
                });
            }
            return new OfficeChartData(new[] { "Q1", "Q2", "Q3", "Q4" }, new[] {
                new OfficeSeries("Actual", new[] { 28D, 43D, 61D, 72D }) {
                    Color = OfficeColor.Parse("#0B7FAB"),
                    ShowMarkers = true,
                    MarkerSize = global::OfficeIMO.OfficeLength.Points(7),
                    StrokeWidth = global::OfficeIMO.OfficeLength.Points(1.8)
                },
                new OfficeSeries("Target", new[] { 35D, 50D, 65D, 80D }) {
                    Color = OfficeColor.Parse("#4CAF50"),
                    ShowMarkers = true,
                    MarkerSize = global::OfficeIMO.OfficeLength.Points(7),
                    StrokeWidth = global::OfficeIMO.OfficeLength.Points(1.8),
                    StrokeDashStyle = kind == OfficeChartType.Line || kind == OfficeChartType.LineStacked || kind == OfficeChartType.LineStacked100 ||
                        kind == OfficeChartType.Area || kind == OfficeChartType.AreaStacked || kind == OfficeChartType.AreaStacked100 ||
                        kind == OfficeChartType.Radar ? OfficeStrokeDashStyle.Dash : null
                }
            });
        }

        [Theory]
        [InlineData(OfficeChartType.Column3DStacked, "bar3DChart")]
        [InlineData(OfficeChartType.Line3D, "line3DChart")]
        [InlineData(OfficeChartType.Area3D, "area3DChart")]
        [InlineData(OfficeChartType.Pie3D, "pie3DChart")]
        public void ThreeDimensionalChart_IsValidAndAcceptsNewDataAfterReload(OfficeChartType kind, string groupName) {
            string[] names = kind == OfficeChartType.Pie3D ? new[] { "Share" } : new[] { "Actual", "Target" };
            OfficeChartData Data(double offset) => new(new[] { "Q1", "Q2" },
                names.Select((name, index) => new OfficeSeries(name, new[] { offset + index + 1D, offset + index + 2D })));
            byte[] saved;
            using (PowerPointDocument presentation = PowerPointDocument.Create()) {
                presentation.AddSlide().AddChart(kind, Data(0));
                saved = presentation.ToBytes();
            }
            using (PowerPointDocument loaded = PowerPointDocument.Load(new MemoryStream(saved))) {
                loaded.Slides[0].Charts.Single().UpdateData(Data(10));
                saved = loaded.ToBytes();
            }

            using PresentationDocument package = PresentationDocument.Open(new MemoryStream(saved), false);
            Chart chart = package.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!.Descendants<Chart>().Single();
            Assert.Single(chart.Elements<View3D>());
            var group = chart.PlotArea!.ChildElements.Single(element => element.LocalName.EndsWith("Chart", StringComparison.Ordinal));
            Assert.Equal(groupName, group.LocalName);
            Assert.Equal(new[] { "11", "12" }, group.ChildElements.First(element => element.LocalName == "ser")
                .Descendants<Values>().Single().Descendants<NumericValue>().Select(value => value.Text));
            Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365).Validate(package));
        }

        private static C.DateAxis ReplaceWithDateAxis(C.PlotArea plotArea, C.CategoryAxis categoryAxis) {
            var dateAxis = new C.DateAxis();
            foreach (var child in categoryAxis.ChildElements) {
                if (child is C.AxisId or C.Scaling or C.Delete or C.AxisPosition or
                    C.MajorGridlines or C.MinorGridlines or C.Title or C.NumberingFormat or
                    C.MajorTickMark or C.MinorTickMark or C.TickLabelPosition or
                    C.ChartShapeProperties or C.TextProperties or C.CrossingAxis or
                    C.Crosses or C.CrossesAt or C.AutoLabeled or C.LabelOffset) {
                    dateAxis.AddChild(child.CloneNode(true), true);
                }
            }
            plotArea.ReplaceChild(dateAxis, categoryAxis);
            return dateAxis;
        }

        private static OfficeChartData CreateComboData() => new(
            new[] { "Q1", "Q2", "Q3", "Q4" }, new[] {
                new OfficeSeries("Revenue", new[] { 120D, 145D, 172D, 190D }) {
                    Color = OfficeColor.Parse("#0B7FAB"),
                    ShowMarkers = false,
                    ChartType = OfficeChartType.ColumnClustered
                },
                new OfficeSeries("Margin", new[] { 22D, 26D, 31D, 35D }) {
                    Color = OfficeColor.Parse("#E85D04"),
                    ShowMarkers = true,
                    MarkerSize = global::OfficeIMO.OfficeLength.Points(8),
                    MarkerShape = OfficeChartMarkerShape.Circle,
                    StrokeWidth = global::OfficeIMO.OfficeLength.Points(2),
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            });
    }
}
