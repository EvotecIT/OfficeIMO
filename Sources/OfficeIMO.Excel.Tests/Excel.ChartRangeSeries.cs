using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void ChartCachesHoldTheValuesCalculatedOnSave() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.CalculatedCache.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                for (int row = 1; row <= 3; row++) {
                    sheet.CellValue(row, 1, "Q" + row);
                    sheet.CellValue(row, 2, row * 10);
                    sheet.CellFormula(row, 3, $"B{row}*2");
                }
                sheet.AddChart(OfficeChartType.ColumnClustered, new[] { new ExcelChartSeriesRange("Double", "A1:A3", "C1:C3") });
                document.Save(new ExcelSaveOptions { EvaluateFormulasBeforeSave = true });
            }

            using var spreadsheet = SpreadsheetDocument.Open(filePath, false);
            C.Values values = GetWorksheetPartByName(spreadsheet, "Data").DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.Values>().Single();
            Assert.Equal(new[] { "20", "40", "60" }, values.Descendants<C.NumericValue>().Select(value => value.Text));
        }

        [Fact]
        public void Test_ExcelCharts_FromRanges_RejectSuppliedCacheWithShortSeries() {
            using var document = ExcelDocument.Create(new MemoryStream());
            var sheet = document.AddSheet("Data");
            var cache = new ExcelChartData(new[] { "NA", "EU", "APAC" },
                new[] { new ExcelChartSeries("Sales", new[] { 1d, 2d }, new[] { 1d, 2d }) });

            Assert.Throws<ArgumentException>(() => sheet.AddChart(OfficeChartType.ColumnClustered,
                new[] { new ExcelChartSeriesRange("Sales", "A2:A4", "B2:B4") },
                new OfficeIMO.Excel.ExcelChartOptions { CachedData = cache }));
            Assert.Empty(sheet.Charts);
        }

        [Fact]
        public void Test_ExcelCharts_FromRanges_ReferenceNonAdjacentColumnsWithoutChartDataSheet() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.NonAdjacentRanges.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                // Bulk-written rows stay on the direct save path, so the cache is read from that model.
                sheet.WriteData(ExpectedRegions().Select((region, i) => (Id: i + 1, Region: region, Sales: 10d * (i + 1), Target: 15d * (i + 1))),
                    ("Id", row => row.Id), ("Region", row => row.Region), ("Note", _ => "n/a"),
                    ("Sales", row => row.Sales), ("Target", row => row.Target));

                sheet.AddChart(OfficeChartType.ColumnClustered, new[] {
                    new ExcelChartSeriesRange("Sales", "B2:B4", "D2:D4"),
                    new ExcelChartSeriesRange("Target", "B2:B4", "E2:E4")
                }, new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 8, Title = "Sales by region" });
                sheet.AddChart(OfficeChartType.Line, new[] { new ExcelChartSeriesRange("Target", "B2:B4", "E2:E4") },
                    new OfficeIMO.Excel.ExcelChartOptions { Row = 22, Column = 8, IncludeCachedData = false });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Single(spreadsheet.WorkbookPart!.Workbook.Sheets!.OfType<Sheet>());
                var charts = GetWorksheetPartByName(spreadsheet, "Data").DrawingsPart!.ChartParts
                    .Select(part => part.ChartSpace!.Descendants<C.PlotArea>().Single()).ToList();
                C.PlotArea cached = charts.Single(plot => plot.GetFirstChild<C.BarChart>() != null);
                C.PlotArea linked = charts.Single(plot => plot.GetFirstChild<C.LineChart>() != null);

                var series = cached.Descendants<C.BarChartSeries>().ToList();
                Assert.Equal(new[] { "'Data'!$B$2:$B$4", "'Data'!$B$2:$B$4" },
                    series.Select(item => item.GetFirstChild<C.CategoryAxisData>()!.Descendants<C.Formula>().Single().Text));
                Assert.Equal(new[] { "'Data'!$D$2:$D$4", "'Data'!$E$2:$E$4" },
                    series.Select(item => item.GetFirstChild<C.Values>()!.Descendants<C.Formula>().Single().Text));
                Assert.Equal(new[] { "Sales", "Target" }, series.Select(item => item.GetFirstChild<C.SeriesText>()!.InnerText));
                Assert.Equal(ExpectedRegions(), series[0].GetFirstChild<C.CategoryAxisData>()!.Descendants<C.StringPoint>().Select(point => point.InnerText));
                Assert.Equal(new[] { "15", "30", "45" }, series[1].GetFirstChild<C.Values>()!.Descendants<C.NumericPoint>().Select(point => point.InnerText));

                C.LineChartSeries linkedSeries = linked.Descendants<C.LineChartSeries>().Single();
                Assert.Equal("'Data'!$E$2:$E$4", linkedSeries.GetFirstChild<C.Values>()!.Descendants<C.Formula>().Single().Text);
                Assert.Empty(linkedSeries.Descendants<C.NumberingCache>());

                var errors = new OpenXmlValidator().Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var reloaded = ExcelDocument.Load(filePath)) {
                ExcelChart chart = reloaded["Data"].Charts.Single(item => item.ChartType == OfficeChartType.ColumnClustered);
                Assert.True(chart.TryGetData(out ExcelChartData data));
                Assert.Equal(ExpectedRegions(), data.Categories);
                Assert.Equal(new[] { 10d, 20d, 30d }, data.Series[0].Values);
            }

            static string[] ExpectedRegions() => new[] { "NA", "EU", "APAC" };
        }
    }
}
