using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private static ExcelSheet AddErrorBarData(ExcelDocument document) {
            ExcelSheet sheet = document.AddSheet("Data");
            string[] months = { "Jan", "Feb", "Mar" };
            double[] values = { 10, 20, 15 }, plus = { 1, 2, 3 }, minus = { 0.5, 1, 1.5 };
            for (int i = 0; i < months.Length; i++) {
                sheet.CellValue(i + 2, 1, months[i]);
                sheet.CellValue(i + 2, 2, values[i]);
                sheet.CellValue(i + 2, 3, plus[i]);
                sheet.CellValue(i + 2, 4, minus[i]);
            }
            return sheet;
        }

        private static OfficeChartData ErrorBarChartData() => new(
            new[] { "Jan", "Feb", "Mar" },
            new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 15d }) });

        [Fact]
        public void ErrorBars_AuthorReadBackAndClearOnCategorySeries() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ErrorBars.Category.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = AddErrorBarData(document);
                ExcelChart line = sheet.AddChart(OfficeChartType.Line, ErrorBarChartData(), new ExcelChartOptions { Row = 6, Column = 1 });
                line.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear))
                    .SetSeriesErrorBars("sales", new OfficeChartErrorBars(OfficeChartErrorBarValueType.Custom, plusReference: "C2:C4", minusReference: "=Data!D2:D4",
                        endCap: false, color: OfficeColor.Parse("7F7F7F"), width: OfficeLength.Points(1.5)));
                ExcelChart column = sheet.AddChart(OfficeChartType.ColumnClustered, ErrorBarChartData(), new ExcelChartOptions { Row = 6, Column = 8 });
                column.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.StandardDeviation, 2D, OfficeChartErrorBarType.Plus));
                // A category series has one set of bars: setting them again replaces the first.
                column.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Percentage, 5D, OfficeChartErrorBarType.Minus));
                Assert.Throws<InvalidOperationException>(() => column.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Fixed,
                    direction: OfficeChartErrorBarDirection.X)));
                Assert.Throws<ArgumentException>(() => column.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Fixed, plusReference: "C2:C4")));
                Assert.Throws<ArgumentException>(() => column.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Custom)));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
                C.ChartSpace[] charts = GetWorksheetPartByName(spreadsheet, "Data").DrawingsPart!.ChartParts
                    .Select(part => part.ChartSpace).OrderBy(space => space.Descendants<C.LineChart>().Any() ? 0 : 1).ToArray();

                C.LineChartSeries lineSeries = charts[0].Descendants<C.LineChartSeries>().Single();
                C.ErrorBars custom = lineSeries.GetFirstChild<C.ErrorBars>()!;
                Assert.IsType<C.Trendline>(custom.PreviousSibling());
                Assert.Null(custom.ErrorDirection);
                Assert.Equal(C.ErrorValues.Custom, custom.ErrorBarValueType!.Val!.Value);
                Assert.True(custom.NoEndCap!.Val!.Value);
                Assert.Equal("'Data'!$C$2:$C$4", custom.Plus!.NumberReference!.Formula!.Text);
                Assert.Equal("'Data'!$D$2:$D$4", custom.Minus!.NumberReference!.Formula!.Text);
                Assert.Equal(new[] { "0.5", "1", "1.5" }, custom.Minus.NumberReference.NumberingCache!.Elements<C.NumericPoint>().Select(p => p.NumericValue!.Text));
                Assert.Equal(19050, custom.ChartShapeProperties!.GetFirstChild<A.Outline>()!.Width!.Value);

                C.ErrorBars percentage = charts[1].Descendants<C.BarChartSeries>().Single().Elements<C.ErrorBars>().Single();
                Assert.Equal(C.ErrorBarValues.Minus, percentage.ErrorBarType!.Val!.Value);
                Assert.Equal(C.ErrorValues.Percentage, percentage.ErrorBarValueType!.Val!.Value);
                Assert.Equal(5D, percentage.ErrorBarValue!.Val!.Value);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelChart[] charts = document.Sheets.Single(s => s.Name == "Data").Charts.ToArray();
                ExcelChart line = charts.Single(c => c.GetSeriesErrorBars(0).Single().ValueType == OfficeChartErrorBarValueType.Custom);
                OfficeChartErrorBars custom = line.GetSeriesErrorBars("Sales").Single();
                Assert.Equal(OfficeChartErrorBarDirection.Y, custom.Direction);
                Assert.Equal(OfficeChartErrorBarType.Both, custom.Type);
                Assert.False(custom.EndCap);
                Assert.Equal("'Data'!$C$2:$C$4", custom.PlusReference);
                Assert.Equal(new[] { 1d, 2d, 3d }, custom.PlusValues);
                Assert.Equal(new[] { 0.5d, 1d, 1.5d }, custom.MinusValues);
                Assert.Equal("7F7F7F", custom.Color!.Value.ToRgbHex());
                Assert.Equal(1.5D, custom.Width!.Value.ToPoints(), 3);

                ExcelChart column = charts.Single(c => !ReferenceEquals(c, line) && c.GetSeriesErrorBars(0).Count == 1);
                OfficeChartErrorBars percentage = column.GetSeriesErrorBars(0).Single();
                Assert.Equal((OfficeChartErrorBarValueType.Percentage, 5D, OfficeChartErrorBarType.Minus, true),
                    (percentage.ValueType, percentage.Value, percentage.Type, percentage.EndCap));
                Assert.Null(percentage.Color);

                column.SetSeriesErrorBars(0, null);
                Assert.Empty(column.GetSeriesErrorBars(0));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Single(spreadsheet.WorkbookPart!.WorksheetParts.SelectMany(p => p.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>())
                    .SelectMany(part => part.ChartSpace.Descendants<C.ErrorBars>()));
            }
        }

        [Fact]
        public void ErrorBars_ScatterSeriesKeepsOneSetPerDirectionInSchemaOrder() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ErrorBars.Scatter.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = AddErrorBarData(document);
                for (int row = 2; row <= 4; row++) sheet.CellValue(row, 1, row * 1.5);
                ExcelChart scatter = sheet.AddChart(OfficeChartType.Scatter,
                    ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Sales", "A2:A4", "B2:B4") }), new ExcelChartOptions { Row = 6, Column = 1 });
                scatter.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.StandardError))
                    .SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Fixed, 0.25D, direction: OfficeChartErrorBarDirection.X))
                    .SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Fixed, 2D, OfficeChartErrorBarType.Plus));

                IReadOnlyList<OfficeChartErrorBars> bars = scatter.GetSeriesErrorBars(0);
                Assert.Equal(new[] { OfficeChartErrorBarDirection.X, OfficeChartErrorBarDirection.Y }, bars.Select(b => b.Direction));
                Assert.Equal((OfficeChartErrorBarValueType.Fixed, 2D, OfficeChartErrorBarType.Plus), (bars[1].ValueType, bars[1].Value, bars[1].Type));

                OfficeChartErrorBars horizontal = scatter.GetSeriesErrorBars(0).Single(item => item.Direction == OfficeChartErrorBarDirection.X);
                scatter.SetSeriesErrorBars(0, null).SetSeriesErrorBars(0, horizontal);
                Assert.Equal(OfficeChartErrorBarDirection.X, scatter.GetSeriesErrorBars(0).Single().Direction);
                scatter.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.StandardError));
                document.Save();
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
            Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
            C.ScatterChartSeries series = GetWorksheetPartByName(spreadsheet, "Data").DrawingsPart!.ChartParts.Single()
                .ChartSpace.Descendants<C.ScatterChartSeries>().Single();
            C.ErrorBars[] errorBars = series.Elements<C.ErrorBars>().ToArray();
            Assert.Equal(new[] { C.ErrorBarDirectionValues.X, C.ErrorBarDirectionValues.Y }, errorBars.Select(b => b.ErrorDirection!.Val!.Value));
            Assert.Equal(C.ErrorValues.StandardError, errorBars[1].ErrorBarValueType!.Val!.Value);
            Assert.Null(errorBars[1].ErrorBarValue);
            Assert.IsType<C.XValues>(errorBars[1].NextSibling());
        }

        [Fact]
        public void ErrorBars_ReadBackBarsCanBeSetOnAnotherSeries() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = AddErrorBarData(document);
            ExcelChart source = sheet.AddChart(OfficeChartType.Line, ErrorBarChartData(), new ExcelChartOptions { Row = 6, Column = 1 });
            source.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Custom, plusReference: "C2:C4", endCap: false));
            // Bars from other producers can hold literal amounts rather than ranges.
            var literal = new OfficeChartErrorBars(OfficeChartErrorBarValueType.Custom, 0D, OfficeChartErrorBarType.Minus, true, false,
                null, new[] { 1D, 2D, 3D });

            ExcelChart target = sheet.AddChart(OfficeChartType.Line, ErrorBarChartData(), new ExcelChartOptions { Row = 6, Column = 8 });
            target.SetSeriesErrorBars(0, source.GetSeriesErrorBars(0).Single());
            OfficeChartErrorBars copied = target.GetSeriesErrorBars(0).Single();
            Assert.Equal(("'Data'!$C$2:$C$4", false), (copied.PlusReference, copied.EndCap));

            target.SetSeriesErrorBars(0, literal);
            OfficeChartErrorBars stored = target.GetSeriesErrorBars(0).Single();
            Assert.Equal((OfficeChartErrorBarType.Minus, (string?)null), (stored.Type, stored.MinusReference));
            Assert.Equal(new[] { 1D, 2D, 3D }, stored.MinusValues);
        }

        [Fact]
        public void ChartSheets_CreateFromChartOptionsListEditAndRemove() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ChartSheets.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = AddErrorBarData(document);
                ExcelChart column = sheet.AddChart(OfficeChartType.ColumnClustered, ErrorBarChartData(),
                    new ExcelChartOptions { ChartSheetName = "Sales Chart", Title = "Sales" });
                Assert.Equal("Sales Chart", column.ChartSheet!.Name);
                column.SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Custom, plusReference: "C2:C4"));
                sheet.AddChart(OfficeChartType.Pie, "A1:B4", new ExcelChartOptions { ChartSheetName = string.Empty });
                sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Sales", "C2:C4", "B2:B4") }),
                    new ExcelChartOptions { ChartSheetName = "Spread" });
                sheet.AddChart(OfficeChartType.Line, ErrorBarChartData(), new ExcelChartOptions { Row = 6, Column = 1 });
                Assert.Empty(sheet.Charts.Where(chart => chart.ChartSheet != null));
                Assert.Single(sheet.Charts);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
                WorkbookPart workbook = spreadsheet.WorkbookPart!;
                Assert.Equal(new[] { "Data", "Sales Chart", "Chart1", "Spread" },
                    workbook.Workbook.Sheets!.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>()
                        .Where(s => s.State == null).Select(s => s.Name!.Value));
                ChartsheetPart[] chartSheets = workbook.ChartsheetParts.ToArray();
                Assert.Equal(3, chartSheets.Length);
                Assert.All(chartSheets, part => Assert.Single(part.DrawingsPart!.ChartParts));
                Assert.Single(GetWorksheetPartByName(spreadsheet, "Data").DrawingsPart!.ChartParts);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                IReadOnlyList<ExcelChartSheet> chartSheets = document.ChartSheets;
                Assert.Equal(new[] { "Sales Chart", "Chart1", "Spread" }, chartSheets.Select(s => s.Name));
                Assert.DoesNotContain(document.Sheets, s => s.Name == "Spread");
                ExcelChart sales = chartSheets[0].Chart!;
                Assert.Equal(chartSheets[0].Name, sales.ChartSheet!.Name);
                Assert.True(sales.TryGetSnapshot(out ExcelChartInfo snapshot));
                Assert.Equal(new[] { 10d, 20d, 15d }, snapshot.Data.Series.Single().Values);
                Assert.Equal("'Data'!$C$2:$C$4", sales.GetSeriesErrorBars(0).Single().PlusReference);
                sales.SetTitle("Edited");

                chartSheets[1].Remove();
                Assert.Throws<InvalidOperationException>(() => chartSheets[1].Remove());
                Assert.Equal(new[] { "Sales Chart", "Spread" }, document.ChartSheets.Select(s => s.Name));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
                WorkbookPart workbook = spreadsheet.WorkbookPart!;
                Assert.Equal(2, workbook.ChartsheetParts.Count());
                Assert.Contains("Edited", workbook.ChartsheetParts.First(p => p.Uri == workbook.GetPartById(
                    workbook.Workbook.Sheets!.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().Single(s => s.Name == "Sales Chart").Id!.Value!).Uri)
                    .DrawingsPart!.ChartParts.Single().ChartSpace.InnerText);
            }
        }

        [Fact]
        public void ChartSheets_LastVisibleSheetCannotBeRemoved() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = AddErrorBarData(document);
            ExcelChart chart = sheet.AddChart(OfficeChartType.Line, ErrorBarChartData(), new ExcelChartOptions { ChartSheetName = "Trend" });
            sheet.SetHidden(true);
            Assert.Throws<InvalidOperationException>(() => chart.ChartSheet!.Remove());
        }
    }
}
