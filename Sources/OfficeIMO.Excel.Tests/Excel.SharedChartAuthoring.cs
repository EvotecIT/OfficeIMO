using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ExcelCharts_StockAndContourChartsAreDrawnLikeExcel() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Prices");
            OfficeSeries Series(string name, double first) => new(name, new[] { first, first + 1 });
            sheet.AddChart(OfficeChartType.Stock, new OfficeChartData(new[] { "Mon", "Tue" }, new[] { Series("Open", 5), Series("High", 9), Series("Low", 2), Series("Close", 7) }),
                new ExcelChartOptions { Row = 1, Column = 8 });
            sheet.AddChart(OfficeChartType.SurfaceContour, new OfficeChartData(new[] { "1", "2" }, new[] { Series("A", 1), Series("B", 3) }),
                new ExcelChartOptions { Row = 20, Column = 8 });

            C.ChartSpace[] charts = SavedCharts(document);

            C.LineChartSeries[] prices = charts.SelectMany(chart => chart.Descendants<C.LineChartSeries>()).ToArray();
            Assert.Equal(4, prices.Length);
            Assert.All(prices, series => {
                Assert.NotNull(series.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!.GetFirstChild<A.NoFill>());
                Assert.Equal(C.MarkerStyleValues.None, series.GetFirstChild<C.Marker>()!.Symbol!.Val!.Value);
            });
            C.ChartSpace contour = charts.Single(chart => chart.Descendants<C.SurfaceChart>().Any());
            Assert.Equal(C.TickLabelPositionValues.None, contour.Descendants<C.ValueAxis>().Single().GetFirstChild<C.TickLabelPosition>()!.Val!.Value);
        }

        [Fact]
        public void Test_ExcelCharts_PointLabelsAndTrendlinesKeepTheirSettings() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Tons").AddChart(OfficeChartType.ColumnClustered,
                    new OfficeChartData(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("North", new[] { 4d, 6d }) { Trendline = new OfficeChartTrendline(OfficeChartTrendlineType.Linear) } }), new ExcelChartOptions { Row = 1, Column = 6 })
                .SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowValue = true, NumberFormat = "0.0", FillColor = OfficeColor.Parse("FFF2CC"), Position = OfficeChartDataLabelPosition.OutsideEnd })
                .SetSeriesDataLabels(0, 1, new OfficeChartDataLabelTemplate { Bold = true });

            C.ChartSpace chart = SavedCharts(document).Single();
            Assert.Single(chart.Descendants<C.Trendline>());
            C.DataLabel label = Assert.Single(chart.Descendants<C.DataLabel>());

            Assert.Equal("FFF2CC", label.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Equal("0.0", label.GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value);
            Assert.Equal(C.DataLabelPositionValues.OutsideEnd, label.GetFirstChild<C.DataLabelPosition>()!.Val!.Value);
            Assert.True(label.Descendants<A.DefaultRunProperties>().Single().Bold!.Value);
        }

        private static C.ChartSpace[] SavedCharts(ExcelDocument document) {
            using SpreadsheetDocument package = SpreadsheetDocument.Open(new MemoryStream(document.ToBytes()), false);
            Assert.Empty(new OpenXmlValidator().Validate(package));
            return package.WorkbookPart!.WorksheetParts.SelectMany(sheet => sheet.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>())
                .Select(part => (C.ChartSpace)part.ChartSpace!.CloneNode(true)).ToArray();
        }

        [Fact]
        public void Test_ExcelCharts_SharedContractPreservesComboKindsAndSecondaryAxis() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SharedContract.Combo.xlsx");
            var sharedData = new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Adoption", new[] { 42d, 55d, 68d }) {
                        ShowMarkers = false,
                        ShowInLegend = true,
                        ChartType = OfficeChartType.ColumnClustered
                    },
                    new OfficeSeries("Conversion", new[] { 3.2d, 5.1d, 8.4d }) {
                        ShowMarkers = true,
                        ShowInLegend = true,
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Secondary
                    }
                });

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.AddChart(OfficeChartType.ColumnClustered, sharedData, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360), Title = "Shared performance" });
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                ChartPart chartPart = spreadsheet.WorkbookPart!.WorksheetParts
                    .Where(worksheet => worksheet.DrawingsPart != null)
                    .SelectMany(worksheet => worksheet.DrawingsPart!.ChartParts)
                    .Single();
                Assert.Null(chartPart.ChartSpace.Descendants<C.BarChartSeries>().Single()
                    .GetFirstChild<C.Marker>());
                Assert.NotNull(chartPart.ChartSpace.Descendants<C.LineChartSeries>().Single()
                    .GetFirstChild<C.Marker>());
                OpenXmlValidator validator = new();
                var validationErrors = validator.Validate(spreadsheet).ToList();
                Assert.True(validationErrors.Count == 0, string.Join(Environment.NewLine,
                    validationErrors.Select(error => error.Description + Environment.NewLine +
                        error.Node?.OuterXml)));
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelSheet sheet = document.Sheets.Single(item => item.Name == "Shared");
                ExcelChart chart = Assert.Single(sheet.Charts);
                Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
                Assert.Equal("Shared performance", snapshot.Title);
                Assert.Equal(new[] { "Q1", "Q2", "Q3" }, snapshot.Data.Categories);
                Assert.Collection(
                    snapshot.Data.Series,
                    series => {
                        Assert.Equal("Adoption", series.Name);
                        Assert.Equal(OfficeChartType.ColumnClustered, series.ChartType ?? snapshot.ChartType);
                        Assert.Equal(OfficeChartAxisGroup.Primary, series.AxisGroup);
                    },
                    series => {
                        Assert.Equal("Conversion", series.Name);
                        Assert.Equal(OfficeChartType.Line, series.ChartType ?? snapshot.ChartType);
                        Assert.Equal(OfficeChartAxisGroup.Secondary, series.AxisGroup);
                    });
            }
        }

        [Fact]
        public void Test_ExcelCharts_HorizontalSharedContractPreservesSecondaryAxis() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SharedContract.HorizontalSecondary.xlsx");
            var sharedData = new OfficeChartData(new[] { "North", "South" }, new[] {
                new OfficeSeries("Primary", new[] { 42D, 55D }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.BarClustered
                },
                new OfficeSeries("Secondary", new[] { 4.2D, 5.5D }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.BarClustered,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            });

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.AddChart(OfficeChartType.BarClustered, sharedData, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Title = "Horizontal secondary" });
                document.Save();
            }

            using ExcelDocument reopened = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            ExcelSheet reopenedSheet = reopened.Sheets.Single(item => item.Name == "Shared");
            ExcelChart chart = Assert.Single(reopenedSheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(OfficeChartAxisGroup.Primary, snapshot.Data.Series[0].AxisGroup);
            Assert.Equal(OfficeChartAxisGroup.Secondary, snapshot.Data.Series[1].AxisGroup);
        }

        [Fact]
        public void Test_ExcelCharts_SharedScatterUsesExplicitXValuesWithDisplayLabels() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SharedContract.ScatterLabels.xlsx");
            var sharedData = new OfficeChartData(new[] { "Discovery", "Delivery" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 14D }) { XValues = new[] { 1.25D, 2.75D } }
            });

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.AddChart(OfficeChartType.Scatter, sharedData, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Title = "Explicit X values" });
                document.Save();
            }

            using ExcelDocument reopened = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            ExcelSheet reopenedSheet = reopened.Sheets.Single(item => item.Name == "Shared");
            ExcelChart chart = Assert.Single(reopenedSheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(new[] { 1.25D, 2.75D }, Assert.Single(snapshot.Data.Series).XValues);
        }

        [Fact]
        public void Test_ExcelCharts_SharedBubbleKindIsRejectedInsteadOfFallingBack() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Shared");
            var data = new OfficeChartData(new[] { "1", "2" }, new[] {
                OfficeSeries.CreateBubble("Bubbles",
                    new[] { 1D, 2D }, new[] { 10D, 20D }, new[] { 4D, 9D })
            });

            Assert.Throws<NotSupportedException>(() =>
                sheet.AddChart(OfficeChartType.Bubble, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 }));
            Assert.Empty(sheet.Charts);
            Assert.Single(document.Sheets);
        }

        [Fact]
        public void Test_ExcelCharts_SharedContractPersistsAuthoredSeriesStyles() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SharedContract.Styles.xlsx");
            var sharedData = new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Styled", new[] { 12D, 18D }) {
                    Color = OfficeColor.Parse("#2563EB"),
                    PointColors = new OfficeColor?[] { OfficeColor.Parse("#DC2626"), OfficeColor.Parse("#16A34A") },
                    ShowMarkers = true,
                    ShowInLegend = false,
                    ConnectLine = true,
                    MarkerSize = OfficeLength.Inches(0.125) + OfficeLength.Points(0.5),
                    MarkerShape = OfficeChartMarkerShape.Diamond,
                    MarkerOutlineColor = OfficeColor.Parse("#111827"),
                    MarkerOutlineWidth = global::OfficeIMO.OfficeLength.Points(1.5D),
                    StrokeWidth = global::OfficeIMO.OfficeLength.Points(2.25D),
                    StrokeDashStyle = OfficeStrokeDashStyle.Dash,
                    ChartType = OfficeChartType.Line
                }
            });

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.AddChart(OfficeChartType.Line, sharedData, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                ChartPart chartPart = spreadsheet.WorkbookPart!.WorksheetParts
                    .Where(worksheet => worksheet.DrawingsPart != null)
                    .SelectMany(worksheet => worksheet.DrawingsPart!.ChartParts)
                    .Single();
                C.LegendEntry entry = Assert.Single(chartPart.ChartSpace.Descendants<C.LegendEntry>());
                Assert.Equal(0U, entry.Index!.Val!.Value);
                Assert.True(entry.GetFirstChild<C.Delete>()!.Val!.Value);
                C.Legend legend = entry.Ancestors<C.Legend>().Single();
                Assert.IsType<C.LegendPosition>(legend.ChildElements[0]);
                Assert.IsType<C.LegendEntry>(legend.ChildElements[1]);
                var validationErrors = new OpenXmlValidator().Validate(spreadsheet).ToList();
                Assert.True(validationErrors.Count == 0, string.Join(Environment.NewLine,
                    validationErrors.Select(error => error.Description + Environment.NewLine +
                        error.Node?.OuterXml)));
            }

            using ExcelDocument reopened = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            ExcelChart chart = Assert.Single(reopened.Sheets[0].Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            OfficeSeries series = Assert.Single(snapshot.Data.Series);
            Assert.Equal("2563EB", series.Color?.ToRgbHex());
            Assert.Equal(2.25D, series.StrokeWidth?.ToPoints());
            Assert.Equal(OfficeStrokeDashStyle.Dash, series.StrokeDashStyle);
            Assert.Equal(new[] { "DC2626", "16A34A" }, series.PointColors!.Select(color => color?.ToRgbHex()));
            Assert.Equal(10, series.MarkerSize?.ToPoints());
            Assert.Equal(OfficeChartMarkerShape.Diamond, series.MarkerShape);
            Assert.Equal("111827", series.MarkerOutlineColor?.ToRgbHex());
            Assert.Equal(1.5D, series.MarkerOutlineWidth?.ToPoints());
        }

        [Fact]
        public void Test_ExcelCharts_SharedContractClampsMarkerSizeToChartSchemaLimit() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SharedContract.MarkerSize.xlsx");
            var sharedData = new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Trend", new[] { 12D, 18D }) {
                    ShowMarkers = true,
                    MarkerSize = global::OfficeIMO.OfficeLength.Points(300),
                    ChartType = OfficeChartType.Line
                }
            });

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Shared").AddChart(OfficeChartType.Line, sharedData, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
                document.Save();
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
            C.Marker marker = spreadsheet.WorkbookPart!.WorksheetParts
                .Where(worksheet => worksheet.DrawingsPart != null)
                .SelectMany(worksheet => worksheet.DrawingsPart!.ChartParts)
                .Single().ChartSpace.Descendants<C.Marker>().Single();
            Assert.Equal((byte)72, marker.Size!.Val!.Value);
            Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
        }

        [Fact]
        public void Test_ExcelCharts_SharedComboStylesMatchNativeSeriesIndexes() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SharedContract.InterleavedStyles.xlsx");
            var sharedData = new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Columns A", new[] { 12D, 18D }) {
                    Color = OfficeColor.Parse("#DC2626"),
                    ShowMarkers = false,
                    ChartType = OfficeChartType.ColumnClustered
                },
                new OfficeSeries("Trend", new[] { 14D, 20D }) {
                    Color = OfficeColor.Parse("#16A34A"),
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line
                },
                new OfficeSeries("Columns B", new[] { 10D, 16D }) {
                    Color = OfficeColor.Parse("#2563EB"),
                    ShowMarkers = false,
                    ChartType = OfficeChartType.ColumnClustered
                }
            });

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Shared").AddChart(OfficeChartType.ColumnClustered, sharedData, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
                document.Save();
            }

            using ExcelDocument reopened = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            ExcelChart chart = Assert.Single(reopened.Sheets[0].Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal("DC2626", snapshot.Data.Series.Single(series => series.Name == "Columns A").Color?.ToRgbHex());
            Assert.Equal("16A34A", snapshot.Data.Series.Single(series => series.Name == "Trend").Color?.ToRgbHex());
            Assert.Equal("2563EB", snapshot.Data.Series.Single(series => series.Name == "Columns B").Color?.ToRgbHex());
        }

        [Fact]
        public void Test_ExcelCharts_UpdateRejectsScatterMixedWithCategoryCharts() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Update.ScatterCombo.xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Shared");
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Columns", new[] { 1D, 2D }) {
                        ChartType = OfficeChartType.ColumnClustered,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Trend", new[] { 2D, 3D }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    }
                }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });

            NotSupportedException exception = Assert.Throws<NotSupportedException>(() => chart.UpdateData(
                new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                    new OfficeSeries("Scatter", new[] { 2D, 4D }) {
                        XValues = new[] { 1D, 2D },
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Line", new[] { 3D, 5D }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    }
                })));

            Assert.Equal("Scatter charts cannot be combined with other chart types.", exception.Message);
        }
    }
}
