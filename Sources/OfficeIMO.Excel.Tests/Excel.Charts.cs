using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Reports;
using Xunit;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        private const int DefaultChartFontSize = 1100;

        internal static WorksheetPart GetWorksheetPartByName(SpreadsheetDocument spreadsheet, string sheetName) {
            var workbookPart = spreadsheet.WorkbookPart!;
            var sheet = workbookPart.Workbook.Sheets!
                .OfType<Sheet>()
                .First(sheet => string.Equals(sheet.Name?.Value, sheetName, StringComparison.Ordinal));
            return (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
        }

        private static WorksheetPart GetWorksheetPartWithCharts(SpreadsheetDocument spreadsheet) {
            var worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts
                .FirstOrDefault(part => part.DrawingsPart?.ChartParts.Any() == true);
            Assert.NotNull(worksheetPart);
            return worksheetPart!;
        }

        [Fact]
        public void Test_ExcelChartData_PublicConstructorsSnapshotMutableInputs() {
            var categories = new List<string> { "Q1", "Q2" };
            var values = new List<double> { 10d, 20d };
            var sourceSeries = new List<OfficeSeries> {
                new OfficeSeries("Sales", values)
            };

            var data = new OfficeChartData(categories, sourceSeries);
            categories[0] = "Changed";
            values[0] = 99d;
            sourceSeries.Clear();

            Assert.Equal(new[] { "Q1", "Q2" }, data.Categories);
            Assert.Single(data.Series);
            Assert.Equal(new[] { 10d, 20d }, data.Series[0].Values);
        }

        [Fact]
        public void Test_ExcelCharts_CanCreateChartFromData() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Basic.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3", "Q4" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10d, 20d, 25d, 30d }),
                        new OfficeSeries("Target", new[] { 12d, 22d, 24d, 32d })
                    });

                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Quarterly" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                Assert.NotNull(wsPart.DrawingsPart);
                Assert.True(wsPart.DrawingsPart!.ChartParts.Any());

                var hiddenSheets = spreadsheet.WorkbookPart!.Workbook!.Sheets!
                    .OfType<Sheet>()
                    .Where(s => s.State?.Value == SheetStateValues.Hidden)
                    .ToList();
                Assert.Single(hiddenSheets);

                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_ExcelCharts_DataPointStyling_WritesPointOverride() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.DataPointStyle.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10d, 20d, 15d })
                    });

                ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Quarterly" });

                chart.SetDataPointStyle(chart.FindSeriesIndex("Sales"), 1, new OfficeChartPointStyle(OfficeColor.Parse("#C00000"), outlineColor: OfficeColor.Parse("#7030A0"), outlineWidth: OfficeLength.Points(1.25)));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                ChartPart chartPart = wsPart.DrawingsPart!.ChartParts.Single();
                C.DataPoint point = chartPart.ChartSpace!.Descendants<C.DataPoint>().Single();
                Assert.Equal(1U, point.GetFirstChild<C.Index>()!.Val!.Value);
                Assert.Contains(point.Descendants<A.RgbColorModelHex>(), color => color.Val!.Value == "C00000");
                Assert.Contains(point.Descendants<A.RgbColorModelHex>(), color => color.Val!.Value == "7030A0");
                Assert.Equal(15875, point.Descendants<A.Outline>().Single().Width!.Value);
            }
        }

        [Fact]
        public void ChartAddedAfterPackageImportAvoidsNewlyImportedAxisIds() {
            using var source = ExcelDocument.Create();
            using var target = ExcelDocument.Create();
            var incoming = source.AddSheet("Incoming");
            var local = target.AddSheet("Local");
            var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });
            static OfficeIMO.Excel.ExcelChartOptions At(int row) => new() { Row = row, Column = 5 };
            local.AddChart(OfficeChartType.Line, data, At(1));
            incoming.AddChart(OfficeChartType.Line, data, At(1));
            incoming.AddChart(OfficeChartType.Line, data, At(20));
            target.ImportSheet(incoming, "Imported", options: new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package });
            local.AddChart(OfficeChartType.Line, data, At(20));

            using var book = SpreadsheetDocument.Open(new MemoryStream(target.ToBytes()), false);
            static HashSet<uint> Axes(WorksheetPart sheet) => sheet.DrawingsPart!.ChartParts
                .SelectMany(part => part.ChartSpace.Descendants<C.AxisId>()).Select(id => id.Val!.Value).ToHashSet();
            var imported = Axes(GetWorksheetPartByName(book, "Imported"));
            var after = Axes(GetWorksheetPartByName(book, "Local"));
            Assert.Equal(4, imported.Count);
            Assert.Equal(2, after.Except(imported).Count());
        }

        [Fact]
        public void Test_ExcelCharts_ChartAddedToLoadedWorkbookAvoidsExistingAxisIds()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.LoadedAxisIds.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Summary");
                sheet.Cell(1, 1).Value("Quarter");
                sheet.Cell(1, 2).Value("Sales");
                sheet.Cell(2, 1).Value("Q1");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(3, 1).Value("Q2");
                sheet.Cell(3, 2).Value(20);
                sheet.AddChart(OfficeChartType.Line, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Title = "First", HasHeaders = true });
                document.Save();
            }

            // Move the saved chart's axes far above any id this process has handed out, so the new chart
            // avoids them only through the load-time scan.
            var existing = new HashSet<uint>();
            using (var spreadsheet = SpreadsheetDocument.Open(filePath, true))
            {
                var chartSpace = GetWorksheetPartWithCharts(spreadsheet).DrawingsPart!.ChartParts.Single().ChartSpace!;
                uint highest = Math.Max(chartSpace.Descendants<C.AxisId>().Max(axis => axis.Val!.Value), uint.MaxValue / 2);
                var remapped = new Dictionary<uint, uint>();
                foreach (OpenXmlLeafElement axisReference in chartSpace.Descendants<C.AxisId>().Cast<OpenXmlLeafElement>()
                    .Concat(chartSpace.Descendants<C.CrossingAxis>()))
                {
                    var val = axisReference.GetAttribute("val", string.Empty);
                    uint original = uint.Parse(val.Value!);
                    if (!remapped.TryGetValue(original, out uint moved)) remapped[original] = moved = highest + 1 + (uint)remapped.Count;
                    axisReference.SetAttribute(new OpenXmlAttribute("val", string.Empty, moved.ToString()));
                    existing.Add(moved);
                }
                chartSpace.Save();
            }

            using (var document = ExcelDocument.Load(filePath))
            {
                document.Sheets[0].AddChart(OfficeChartType.Line, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 20, Column = 6, Title = "Second", HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                var charts = GetWorksheetPartWithCharts(spreadsheet).DrawingsPart!.ChartParts
                    .Select(part => part.ChartSpace!.Descendants<C.AxisId>().Select(axis => axis.Val!.Value).ToList()).ToList();
                Assert.Equal(2, charts.Count);
                List<uint> added = charts.Single(ids => !ids.All(existing.Contains));
                Assert.All(added, id => Assert.DoesNotContain(id, existing));
                Assert.All(added, id => Assert.InRange(id, 1U, (uint)int.MaxValue));
            }
        }

        [Fact]
        public void Test_ExcelCharts_FluentRangeBuilder_CreatesChart()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.FluentRange.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Summary");
                sheet.Cell(1, 1).Value("Quarter");
                sheet.Cell(1, 2).Value("Sales");
                sheet.Cell(1, 3).Value("Target");
                sheet.Cell(2, 1).Value("Q1");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(2, 3).Value(12);
                sheet.Cell(3, 1).Value("Q2");
                sheet.Cell(3, 2).Value(20);
                sheet.Cell(3, 3).Value(22);
                sheet.AddChart(OfficeChartType.Line, "A1:C3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Quarterly", IncludeCachedData = true, HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.Single();
                var chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                Assert.Equal("Quarterly", chart.Title!.Descendants<A.Text>().First().Text);
                Assert.NotNull(chart.PlotArea!.GetFirstChild<C.LineChart>());
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_ExcelCharts_RadarChart_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Radar.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Coverage");
                sheet.Cell(1, 1).Value("Area");
                sheet.Cell(1, 2).Value("Current");
                sheet.Cell(1, 3).Value("Target");
                sheet.Cell(2, 1).Value("Mail");
                sheet.Cell(2, 2).Value(3);
                sheet.Cell(2, 3).Value(5);
                sheet.Cell(3, 1).Value("DNS");
                sheet.Cell(3, 2).Value(4);
                sheet.Cell(3, 3).Value(5);
                sheet.Cell(4, 1).Value("Identity");
                sheet.Cell(4, 2).Value(2);
                sheet.Cell(4, 3).Value(5);
                var chart = sheet.AddChart(OfficeChartType.Radar, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Coverage", IncludeCachedData = true, HasHeaders = true });
                chart.UpdateData(new OfficeChartData(new[] { "Mail", "DNS", "Identity", "Device" }, new[] { new OfficeSeries("Current", new[] { 4d, 3d, 5d, 2d }) {
                    ChartType = OfficeChartType.Radar,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Target", new[] { 5d, 5d, 5d, 4d }) {
                    ChartType = OfficeChartType.Radar,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                chart.SetSeriesLineColor("Current", OfficeColor.Parse("2563EB"), width: OfficeLength.Points(1.25)).SetSeriesMarker("Target", OfficeChartMarkerShape.Circle, size: OfficeLength.Points(6), fillColor: OfficeColor.Parse("F97316"), lineColor: OfficeColor.Parse("7C2D12"));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.Single();
                var chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                var plotArea = chart.GetFirstChild<C.PlotArea>()!;
                var radarChart = plotArea.GetFirstChild<C.RadarChart>();
                Assert.NotNull(radarChart);
                Assert.Equal(C.RadarStyleValues.Standard, radarChart!.RadarStyle?.Val?.Value);
                Assert.Equal("Coverage", chart.Title!.Descendants<A.Text>().First().Text);
                Assert.Equal(2, radarChart.Elements<C.RadarChartSeries>().Count());
                Assert.Equal(2, radarChart.Elements<C.AxisId>().Count());
                Assert.NotNull(plotArea.GetFirstChild<C.CategoryAxis>());
                Assert.NotNull(plotArea.GetFirstChild<C.ValueAxis>());
                var series = radarChart.Elements<C.RadarChartSeries>().First();
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                var targetSeries = radarChart.Elements<C.RadarChartSeries>().Skip(1).First();
                Assert.Equal(C.MarkerStyleValues.Circle, targetSeries.GetFirstChild<C.Marker>()?.Symbol?.Val?.Value);
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_StockChart_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Stock.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Prices");
                sheet.Cell(1, 1).Value("Date");
                sheet.Cell(1, 2).Value("Open");
                sheet.Cell(1, 3).Value("High");
                sheet.Cell(1, 4).Value("Low");
                sheet.Cell(1, 5).Value("Close");
                sheet.Cell(2, 1).Value("2026-01-01");
                sheet.Cell(2, 2).Value(102);
                sheet.Cell(2, 3).Value(108);
                sheet.Cell(2, 4).Value(99);
                sheet.Cell(2, 5).Value(105);
                sheet.Cell(3, 1).Value("2026-01-02");
                sheet.Cell(3, 2).Value(105);
                sheet.Cell(3, 3).Value(111);
                sheet.Cell(3, 4).Value(101);
                sheet.Cell(3, 5).Value(109);
                sheet.Cell(4, 1).Value("2026-01-03");
                sheet.Cell(4, 2).Value(109);
                sheet.Cell(4, 3).Value(116);
                sheet.Cell(4, 4).Value(106);
                sheet.Cell(4, 5).Value(113);
                var chart = sheet.AddChart(OfficeChartType.Stock, "A1:E4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 7, Width = OfficeLength.Pixels(560), Height = OfficeLength.Pixels(340), Title = "Price Range", IncludeCachedData = true, HasHeaders = true });
                chart.UpdateData(new OfficeChartData(new[] { "2026-01-01", "2026-01-02", "2026-01-03", "2026-01-04" }, new[] { new OfficeSeries("Open", new[] { 102d, 105d, 109d, 112d }) {
                    ChartType = OfficeChartType.Stock,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("High", new[] { 108d, 111d, 116d, 118d }) {
                    ChartType = OfficeChartType.Stock,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Low", new[] { 99d, 101d, 106d, 110d }) {
                    ChartType = OfficeChartType.Stock,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Close", new[] { 105d, 109d, 113d, 116d }) {
                    ChartType = OfficeChartType.Stock,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                chart.SetSeriesLineColor("Close", OfficeColor.Parse("2563EB"), width: OfficeLength.Points(1.25));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.Single();
                var chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                var plotArea = chart.GetFirstChild<C.PlotArea>()!;
                var stockChart = plotArea.GetFirstChild<C.StockChart>();
                Assert.NotNull(stockChart);
                Assert.Equal("Price Range", chart.Title!.Descendants<A.Text>().First().Text);
                Assert.Equal(4, stockChart!.Elements<C.LineChartSeries>().Count());
                Assert.NotNull(stockChart.GetFirstChild<C.HighLowLines>());
                Assert.NotNull(stockChart.GetFirstChild<C.UpDownBars>());
                Assert.Equal(2, stockChart.Elements<C.AxisId>().Count());
                Assert.NotNull(plotArea.GetFirstChild<C.CategoryAxis>());
                Assert.NotNull(plotArea.GetFirstChild<C.ValueAxis>());
                var closeSeries = stockChart.Elements<C.LineChartSeries>().Last();
                var valuesCache = closeSeries.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", closeSeries.OuterXml, StringComparison.OrdinalIgnoreCase);
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_SurfaceChart_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Surface.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Terrain");
                sheet.Cell(1, 1).Value("Zone");
                sheet.Cell(1, 2).Value("Low");
                sheet.Cell(1, 3).Value("Mid");
                sheet.Cell(1, 4).Value("High");
                sheet.Cell(2, 1).Value("North");
                sheet.Cell(2, 2).Value(12);
                sheet.Cell(2, 3).Value(18);
                sheet.Cell(2, 4).Value(24);
                sheet.Cell(3, 1).Value("Central");
                sheet.Cell(3, 2).Value(16);
                sheet.Cell(3, 3).Value(21);
                sheet.Cell(3, 4).Value(29);
                sheet.Cell(4, 1).Value("South");
                sheet.Cell(4, 2).Value(14);
                sheet.Cell(4, 3).Value(20);
                sheet.Cell(4, 4).Value(27);
                var chart = sheet.AddChart(OfficeChartType.Surface, "A1:D4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(560), Height = OfficeLength.Pixels(340), Title = "Surface", IncludeCachedData = true, HasHeaders = true });
                chart.UpdateData(new OfficeChartData(new[] { "North", "Central", "South", "West" }, new[] { new OfficeSeries("Low", new[] { 11d, 15d, 13d, 17d }) {
                    ChartType = OfficeChartType.Surface,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Mid", new[] { 18d, 22d, 19d, 23d }) {
                    ChartType = OfficeChartType.Surface,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("High", new[] { 25d, 30d, 28d, 32d }) {
                    ChartType = OfficeChartType.Surface,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                chart.SetSeriesFillColor("High", OfficeColor.Parse("22C55E"));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.Single();
                var chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                var plotArea = chart.GetFirstChild<C.PlotArea>()!;
                var surfaceChart = plotArea.GetFirstChild<C.Surface3DChart>();
                Assert.NotNull(surfaceChart);
                Assert.Equal("Surface", chart.Title!.Descendants<A.Text>().First().Text);
                Assert.Equal(3, surfaceChart!.Elements<C.SurfaceChartSeries>().Count());
                Assert.Equal(3, surfaceChart.Elements<C.AxisId>().Count());
                Assert.NotNull(plotArea.GetFirstChild<C.CategoryAxis>());
                Assert.NotNull(plotArea.GetFirstChild<C.ValueAxis>());
                Assert.NotNull(plotArea.GetFirstChild<C.SeriesAxis>());
                var highSeries = surfaceChart.Elements<C.SurfaceChartSeries>().Last();
                var valuesCache = highSeries.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("22C55E", highSeries.OuterXml, StringComparison.OrdinalIgnoreCase);
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_SurfaceVariantCharts_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SurfaceVariants.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Surface");
                sheet.Cell(1, 1).Value("Bucket");
                sheet.Cell(1, 2).Value("Low");
                sheet.Cell(1, 3).Value("Mid");
                sheet.Cell(1, 4).Value("High");
                sheet.Cell(2, 1).Value("North");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(2, 3).Value(18);
                sheet.Cell(2, 4).Value(25);
                sheet.Cell(3, 1).Value("East");
                sheet.Cell(3, 2).Value(14);
                sheet.Cell(3, 3).Value(22);
                sheet.Cell(3, 4).Value(30);
                sheet.Cell(4, 1).Value("South");
                sheet.Cell(4, 2).Value(12);
                sheet.Cell(4, 3).Value(20);
                sheet.Cell(4, 4).Value(28);
                var wireframeChart = sheet.AddChart(OfficeChartType.SurfaceWireframe, "A1:D4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Wireframe Surface", IncludeCachedData = true, HasHeaders = true });
                wireframeChart.UpdateData(new OfficeChartData(new[] { "North", "East", "South", "West" }, new[] { new OfficeSeries("Low", new[] { 11d, 15d, 13d, 17d }) {
                    ChartType = OfficeChartType.SurfaceWireframe,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Mid", new[] { 18d, 22d, 19d, 23d }) {
                    ChartType = OfficeChartType.SurfaceWireframe,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("High", new[] { 25d, 30d, 28d, 32d }) {
                    ChartType = OfficeChartType.SurfaceWireframe,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                wireframeChart.SetSeriesFillColor("High", OfficeColor.Parse("22C55E"));
                sheet.AddChart(OfficeChartType.SurfaceContour, "A1:D4", new OfficeIMO.Excel.ExcelChartOptions { Row = 18, Column = 6, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Contour Surface", IncludeCachedData = true, HasHeaders = true });
                sheet.AddChart(OfficeChartType.SurfaceContourWireframe, "A1:D4", new OfficeIMO.Excel.ExcelChartOptions { Row = 35, Column = 6, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Wireframe Contour", IncludeCachedData = true, HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartParts = wsPart.DrawingsPart!.ChartParts.ToList();
                Assert.Equal(3, chartParts.Count);
                var plotAreas = chartParts.Select(part => part.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!).ToList();
                var surface3DChart = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.Surface3DChart>()).Single(chart => chart != null);
                var contourCharts = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.SurfaceChart>()).Where(chart => chart != null).ToList();
                Assert.NotNull(surface3DChart);
                Assert.True(surface3DChart!.GetFirstChild<C.Wireframe>()!.Val!.Value);
                Assert.Equal(3, surface3DChart.Elements<C.SurfaceChartSeries>().Count());
                Assert.Equal(3, surface3DChart.Elements<C.AxisId>().Count());
                Assert.NotNull(plotAreas.First(plotArea => plotArea.GetFirstChild<C.Surface3DChart>() == surface3DChart).GetFirstChild<C.SeriesAxis>());
                var highSeries = surface3DChart.Elements<C.SurfaceChartSeries>().Last();
                var valuesCache = highSeries.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("22C55E", highSeries.OuterXml, StringComparison.OrdinalIgnoreCase);
                Assert.Equal(2, contourCharts.Count);
                Assert.Contains(contourCharts, chart => chart!.GetFirstChild<C.Wireframe>()!.Val!.Value == false);
                Assert.Contains(contourCharts, chart => chart!.GetFirstChild<C.Wireframe>()!.Val!.Value);
                foreach (var contourChart in contourCharts)
                {
                    Assert.Equal(3, contourChart!.Elements<C.SurfaceChartSeries>().Count());
                    Assert.Equal(3, contourChart.Elements<C.AxisId>().Count());
                    Assert.NotNull(plotAreas.First(plotArea => plotArea.GetFirstChild<C.SurfaceChart>() == contourChart).GetFirstChild<C.SeriesAxis>());
                }

                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_Pie3DChart_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Pie3D.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Mix");
                sheet.Cell(1, 1).Value("Category");
                sheet.Cell(1, 2).Value("Share");
                sheet.Cell(2, 1).Value("Mail");
                sheet.Cell(2, 2).Value(42);
                sheet.Cell(3, 1).Value("DNS");
                sheet.Cell(3, 2).Value(28);
                sheet.Cell(4, 1).Value("Identity");
                sheet.Cell(4, 2).Value(30);
                var chart = sheet.AddChart(OfficeChartType.Pie3D, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Workload Mix", IncludeCachedData = true, HasHeaders = true });
                chart.UpdateData(new OfficeChartData(new[] { "Mail", "DNS", "Identity", "Device" }, new[] { new OfficeSeries("Share", new[] { 40d, 24d, 26d, 10d }) {
                    ChartType = OfficeChartType.Pie3D,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                chart.DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true, ShowCategoryName = true, ShowSeriesName = false, ShowLegendKey = false, ShowPercent = false }).SetSeriesFillColor("Share", OfficeColor.Parse("2563EB"));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.Single();
                var chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                var plotArea = chart.GetFirstChild<C.PlotArea>()!;
                var pieChart = plotArea.GetFirstChild<C.Pie3DChart>();
                Assert.NotNull(pieChart);
                Assert.Equal("Workload Mix", chart.Title!.Descendants<A.Text>().First().Text);
                Assert.True(pieChart!.VaryColors?.Val?.Value);
                var series = Assert.Single(pieChart.Elements<C.PieChartSeries>());
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                var labels = pieChart.GetFirstChild<C.DataLabels>();
                Assert.True(labels!.GetFirstChild<C.ShowValue>()!.Val!.Value);
                Assert.True(labels.GetFirstChild<C.ShowCategoryName>()!.Val!.Value);
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_OfPieCharts_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.OfPie.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Share");
                sheet.Cell(1, 1).Value("Segment");
                sheet.Cell(1, 2).Value("Share");
                sheet.Cell(2, 1).Value("Core");
                sheet.Cell(2, 2).Value(40);
                sheet.Cell(3, 1).Value("Growth");
                sheet.Cell(3, 2).Value(24);
                sheet.Cell(4, 1).Value("Services");
                sheet.Cell(4, 2).Value(26);
                sheet.Cell(5, 1).Value("Other");
                sheet.Cell(5, 2).Value(10);
                var pieChart = sheet.AddChart(OfficeChartType.PieOfPie, "A1:B5", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Pie of Pie", IncludeCachedData = true, HasHeaders = true });
                pieChart.UpdateData(new OfficeChartData(new[] { "Core", "Growth", "Services", "Other", "Legacy" }, new[] { new OfficeSeries("Share", new[] { 38d, 25d, 24d, 9d, 4d }) {
                    ChartType = OfficeChartType.PieOfPie,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                pieChart.DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true, ShowCategoryName = true, ShowSeriesName = false, ShowLegendKey = false, ShowPercent = false }).SetSeriesFillColor("Share", OfficeColor.Parse("2563EB"));
                sheet.AddChart(OfficeChartType.BarOfPie, "A1:B5", new OfficeIMO.Excel.ExcelChartOptions { Row = 18, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Bar of Pie", IncludeCachedData = true, HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartParts = wsPart.DrawingsPart!.ChartParts.ToList();
                Assert.Equal(2, chartParts.Count);
                var ofPieCharts = chartParts.Select(part => part.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!.GetFirstChild<C.OfPieChart>()).ToList();
                var pieChart = ofPieCharts.First(chart => chart?.GetFirstChild<C.OfPieType>()?.Val?.Value == C.OfPieValues.Pie);
                var barChart = ofPieCharts.First(chart => chart?.GetFirstChild<C.OfPieType>()?.Val?.Value == C.OfPieValues.Bar);
                Assert.NotNull(pieChart);
                Assert.Single(pieChart!.Elements<C.PieChartSeries>());
                Assert.NotNull(pieChart.GetFirstChild<C.SeriesLines>());
                Assert.Equal((ushort)75, pieChart.GetFirstChild<C.SecondPieSize>()!.Val!.Value);
                Assert.Equal(C.SplitValues.Position, pieChart.GetFirstChild<C.SplitType>()!.Val!.Value);
                var series = Assert.Single(pieChart.Elements<C.PieChartSeries>());
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)5, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                var labels = pieChart.GetFirstChild<C.DataLabels>();
                Assert.True(labels!.GetFirstChild<C.ShowValue>()!.Val!.Value);
                Assert.True(labels.GetFirstChild<C.ShowCategoryName>()!.Val!.Value);
                Assert.NotNull(barChart);
                Assert.Single(barChart!.Elements<C.PieChartSeries>());
                Assert.NotNull(barChart.GetFirstChild<C.SeriesLines>());
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_BarStacked100Variants_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.BarStacked100.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Mix");
                sheet.Cell(1, 1).Value("Quarter");
                sheet.Cell(1, 2).Value("Sales");
                sheet.Cell(1, 3).Value("Target");
                sheet.Cell(2, 1).Value("Q1");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(2, 3).Value(12);
                sheet.Cell(3, 1).Value("Q2");
                sheet.Cell(3, 2).Value(18);
                sheet.Cell(3, 3).Value(20);
                sheet.Cell(4, 1).Value("Q3");
                sheet.Cell(4, 2).Value(24);
                sheet.Cell(4, 3).Value(26);
                var columnChart = sheet.AddChart(OfficeChartType.ColumnStacked100, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "100% Stacked Columns", IncludeCachedData = true, HasHeaders = true });
                columnChart.UpdateData(new OfficeChartData(new[] { "Q1", "Q2", "Q3", "Q4" }, new[] { new OfficeSeries("Sales", new[] { 12d, 19d, 25d, 31d }) {
                    ChartType = OfficeChartType.ColumnStacked100,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Target", new[] { 14d, 21d, 28d, 34d }) {
                    ChartType = OfficeChartType.ColumnStacked100,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                columnChart.SetSeriesFillColor("Sales", OfficeColor.Parse("2563EB")).DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true });
                sheet.AddChart(OfficeChartType.BarStacked100, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 18, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "100% Stacked Bars", IncludeCachedData = true, HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartParts = wsPart.DrawingsPart!.ChartParts.ToList();
                Assert.Equal(2, chartParts.Count);
                var barCharts = chartParts.Select(part => part.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!.GetFirstChild<C.BarChart>()).ToList();
                var columnChart = barCharts.First(chart => chart?.BarDirection?.Val?.Value == C.BarDirectionValues.Column);
                var barChart = barCharts.First(chart => chart?.BarDirection?.Val?.Value == C.BarDirectionValues.Bar);
                Assert.NotNull(columnChart);
                Assert.Equal(C.BarGroupingValues.PercentStacked, columnChart!.BarGrouping?.Val?.Value);
                Assert.Equal(2, columnChart.Elements<C.BarChartSeries>().Count());
                Assert.Equal(2, columnChart.Elements<C.AxisId>().Count());
                var series = columnChart.Elements<C.BarChartSeries>().First();
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                Assert.True(columnChart.GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
                Assert.NotNull(barChart);
                Assert.Equal(C.BarGroupingValues.PercentStacked, barChart!.BarGrouping?.Val?.Value);
                Assert.Equal(2, barChart.Elements<C.AxisId>().Count());
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_Bar3DCharts_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Bar3D.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value("Quarter");
                sheet.Cell(1, 2).Value("Sales");
                sheet.Cell(1, 3).Value("Target");
                sheet.Cell(2, 1).Value("Q1");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(2, 3).Value(12);
                sheet.Cell(3, 1).Value("Q2");
                sheet.Cell(3, 2).Value(18);
                sheet.Cell(3, 3).Value(20);
                sheet.Cell(4, 1).Value("Q3");
                sheet.Cell(4, 2).Value(24);
                sheet.Cell(4, 3).Value(26);
                var columnChart = sheet.AddChart(OfficeChartType.Column3DClustered, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "3D Columns", IncludeCachedData = true, HasHeaders = true });
                columnChart.UpdateData(new OfficeChartData(new[] { "Q1", "Q2", "Q3", "Q4" }, new[] { new OfficeSeries("Sales", new[] { 12d, 19d, 25d, 31d }) {
                    ChartType = OfficeChartType.Column3DClustered,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Target", new[] { 14d, 21d, 28d, 34d }) {
                    ChartType = OfficeChartType.Column3DClustered,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                columnChart.SetSeriesFillColor("Sales", OfficeColor.Parse("2563EB")).DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true });
                sheet.AddChart(OfficeChartType.Bar3DStacked, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 18, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "3D Bars", IncludeCachedData = true, HasHeaders = true });
                sheet.AddChart(OfficeChartType.Column3DStacked100, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 35, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "3D 100% Columns", IncludeCachedData = true, HasHeaders = true });
                sheet.AddChart(OfficeChartType.Bar3DStacked100, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 52, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "3D 100% Bars", IncludeCachedData = true, HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartParts = wsPart.DrawingsPart!.ChartParts.ToList();
                Assert.Equal(4, chartParts.Count);
                var plotAreas = chartParts.Select(part => part.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!).ToList();
                var columnChart = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.Bar3DChart>()).First(chart => chart?.BarDirection?.Val?.Value == C.BarDirectionValues.Column && chart.BarGrouping?.Val?.Value == C.BarGroupingValues.Clustered);
                var barChart = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.Bar3DChart>()).First(chart => chart?.BarDirection?.Val?.Value == C.BarDirectionValues.Bar && chart.BarGrouping?.Val?.Value == C.BarGroupingValues.Stacked);
                var percentColumnChart = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.Bar3DChart>()).First(chart => chart?.BarDirection?.Val?.Value == C.BarDirectionValues.Column && chart.BarGrouping?.Val?.Value == C.BarGroupingValues.PercentStacked);
                var percentBarChart = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.Bar3DChart>()).First(chart => chart?.BarDirection?.Val?.Value == C.BarDirectionValues.Bar && chart.BarGrouping?.Val?.Value == C.BarGroupingValues.PercentStacked);
                Assert.NotNull(columnChart);
                Assert.Equal(C.BarGroupingValues.Clustered, columnChart!.BarGrouping?.Val?.Value);
                Assert.Equal(2, columnChart.Elements<C.BarChartSeries>().Count());
                Assert.Equal(3, columnChart.Elements<C.AxisId>().Count());
                Assert.Equal(C.ShapeValues.Box, columnChart.GetFirstChild<C.Shape>()?.Val?.Value);
                Assert.NotNull(plotAreas.First(plotArea => plotArea.GetFirstChild<C.Bar3DChart>() == columnChart).GetFirstChild<C.SeriesAxis>());
                var series = columnChart.Elements<C.BarChartSeries>().First();
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                Assert.True(columnChart.GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
                Assert.NotNull(barChart);
                Assert.Equal(C.BarGroupingValues.Stacked, barChart!.BarGrouping?.Val?.Value);
                Assert.Equal(3, barChart.Elements<C.AxisId>().Count());
                Assert.NotNull(percentColumnChart);
                Assert.Equal(3, percentColumnChart!.Elements<C.AxisId>().Count());
                Assert.NotNull(plotAreas.First(plotArea => plotArea.GetFirstChild<C.Bar3DChart>() == percentColumnChart).GetFirstChild<C.SeriesAxis>());
                Assert.NotNull(percentBarChart);
                Assert.Equal(3, percentBarChart!.Elements<C.AxisId>().Count());
                Assert.NotNull(plotAreas.First(plotArea => plotArea.GetFirstChild<C.Bar3DChart>() == percentBarChart).GetFirstChild<C.SeriesAxis>());
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_LineStackedVariants_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.LineStacked.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Trend");
                sheet.Cell(1, 1).Value("Month");
                sheet.Cell(1, 2).Value("Actual");
                sheet.Cell(1, 3).Value("Plan");
                sheet.Cell(2, 1).Value("Jan");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(2, 3).Value(12);
                sheet.Cell(3, 1).Value("Feb");
                sheet.Cell(3, 2).Value(15);
                sheet.Cell(3, 3).Value(17);
                sheet.Cell(4, 1).Value("Mar");
                sheet.Cell(4, 2).Value(20);
                sheet.Cell(4, 3).Value(23);
                var stackedChart = sheet.AddChart(OfficeChartType.LineStacked, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Stacked Line", IncludeCachedData = true, HasHeaders = true });
                stackedChart.UpdateData(new OfficeChartData(new[] { "Jan", "Feb", "Mar", "Apr" }, new[] { new OfficeSeries("Actual", new[] { 11d, 16d, 22d, 27d }) {
                    ChartType = OfficeChartType.LineStacked,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Plan", new[] { 12d, 18d, 24d, 29d }) {
                    ChartType = OfficeChartType.LineStacked,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                stackedChart.SetSeriesLineColor("Actual", OfficeColor.Parse("2563EB"), width: OfficeLength.Points(1.25)).SetSeriesMarker("Plan", OfficeChartMarkerShape.Circle, size: OfficeLength.Points(6), fillColor: OfficeColor.Parse("F97316"), lineColor: OfficeColor.Parse("7C2D12")).DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true });
                sheet.AddChart(OfficeChartType.LineStacked100, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 18, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "100% Stacked Line", IncludeCachedData = true, HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartParts = wsPart.DrawingsPart!.ChartParts.ToList();
                Assert.Equal(2, chartParts.Count);
                var lineCharts = chartParts.Select(part => part.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!.GetFirstChild<C.LineChart>()).ToList();
                var stackedChart = lineCharts.First(chart => chart?.Grouping?.Val?.Value == C.GroupingValues.Stacked);
                var percentChart = lineCharts.First(chart => chart?.Grouping?.Val?.Value == C.GroupingValues.PercentStacked);
                Assert.NotNull(stackedChart);
                Assert.Equal(2, stackedChart!.Elements<C.LineChartSeries>().Count());
                Assert.Equal(2, stackedChart.Elements<C.AxisId>().Count());
                var series = stackedChart.Elements<C.LineChartSeries>().First();
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                Assert.True(stackedChart.GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
                var planSeries = stackedChart.Elements<C.LineChartSeries>().Skip(1).First();
                Assert.Equal(C.MarkerStyleValues.Circle, planSeries.GetFirstChild<C.Marker>()?.Symbol?.Val?.Value);
                Assert.NotNull(percentChart);
                Assert.Equal(2, percentChart!.Elements<C.LineChartSeries>().Count());
                Assert.Equal(2, percentChart.Elements<C.AxisId>().Count());
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Theory]
        [InlineData(OfficeChartType.Pie3D, "3-D pie")]
        [InlineData(OfficeChartType.PieOfPie, "pie-of-pie")]
        [InlineData(OfficeChartType.BarOfPie, "bar-of-pie")]
        public void Test_ExcelCharts_SingleSeriesPieVariantsRejectMultipleSeries(OfficeChartType type, string chartName) {
            string filePath = Path.Combine(_directoryWithFiles, $"ExcelCharts.{type}.MultipleSeries.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Share");
                sheet.Cell(1, 1).Value("Segment");
                sheet.Cell(1, 2).Value("Current");
                sheet.Cell(1, 3).Value("Previous");
                sheet.Cell(2, 1).Value("Core");
                sheet.Cell(2, 2).Value(40);
                sheet.Cell(2, 3).Value(35);
                sheet.Cell(3, 1).Value("Growth");
                sheet.Cell(3, 2).Value(24);
                sheet.Cell(3, 3).Value(20);
                sheet.Cell(4, 1).Value("Services");
                sheet.Cell(4, 2).Value(26);
                sheet.Cell(4, 3).Value(30);

                var exception = Assert.Throws<NotSupportedException>(() =>
                    sheet.AddChart(type, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 }));
                Assert.Contains(chartName, exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.Contains("exactly one series", exception.Message, StringComparison.OrdinalIgnoreCase);
            }
        }

        [Fact]
        public void Test_ExcelCharts_Line3DChart_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Line3D.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Trend");
                sheet.Cell(1, 1).Value("Month");
                sheet.Cell(1, 2).Value("Actual");
                sheet.Cell(1, 3).Value("Plan");
                sheet.Cell(2, 1).Value("Jan");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(2, 3).Value(12);
                sheet.Cell(3, 1).Value("Feb");
                sheet.Cell(3, 2).Value(15);
                sheet.Cell(3, 3).Value(17);
                sheet.Cell(4, 1).Value("Mar");
                sheet.Cell(4, 2).Value(20);
                sheet.Cell(4, 3).Value(23);
                var chart = sheet.AddChart(OfficeChartType.Line3D, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "3D Line", IncludeCachedData = true, HasHeaders = true });
                chart.UpdateData(new OfficeChartData(new[] { "Jan", "Feb", "Mar", "Apr" }, new[] { new OfficeSeries("Actual", new[] { 11d, 16d, 22d, 27d }) {
                    ChartType = OfficeChartType.Line3D,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Plan", new[] { 12d, 18d, 24d, 29d }) {
                    ChartType = OfficeChartType.Line3D,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                chart.SetSeriesLineColor("Actual", OfficeColor.Parse("2563EB"), width: OfficeLength.Points(1.25)).SetSeriesMarker("Plan", OfficeChartMarkerShape.Circle, size: OfficeLength.Points(6), fillColor: OfficeColor.Parse("F97316"), lineColor: OfficeColor.Parse("7C2D12")).DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.Single();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var lineChart = plotArea.GetFirstChild<C.Line3DChart>();
                Assert.NotNull(lineChart);
                Assert.Equal(C.GroupingValues.Standard, lineChart!.Grouping?.Val?.Value);
                Assert.Equal(2, lineChart.Elements<C.LineChartSeries>().Count());
                Assert.Equal(3, lineChart.Elements<C.AxisId>().Count());
                Assert.NotNull(lineChart.GetFirstChild<C.GapDepth>());
                Assert.NotNull(plotArea.GetFirstChild<C.SeriesAxis>());
                var series = lineChart.Elements<C.LineChartSeries>().First();
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                Assert.True(lineChart.GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
                var planSeries = lineChart.Elements<C.LineChartSeries>().Skip(1).First();
                Assert.Equal(C.MarkerStyleValues.Circle, planSeries.GetFirstChild<C.Marker>()?.Symbol?.Val?.Value);
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_AreaStackedVariants_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.AreaStacked.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Mix");
                sheet.Cell(1, 1).Value("Month");
                sheet.Cell(1, 2).Value("Services");
                sheet.Cell(1, 3).Value("Licenses");
                sheet.Cell(2, 1).Value("Jan");
                sheet.Cell(2, 2).Value(35);
                sheet.Cell(2, 3).Value(18);
                sheet.Cell(3, 1).Value("Feb");
                sheet.Cell(3, 2).Value(42);
                sheet.Cell(3, 3).Value(23);
                sheet.Cell(4, 1).Value("Mar");
                sheet.Cell(4, 2).Value(48);
                sheet.Cell(4, 3).Value(29);
                var stackedChart = sheet.AddChart(OfficeChartType.AreaStacked, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "Stacked Area", IncludeCachedData = true, HasHeaders = true });
                stackedChart.UpdateData(new OfficeChartData(new[] { "Jan", "Feb", "Mar", "Apr" }, new[] { new OfficeSeries("Services", new[] { 36d, 44d, 50d, 54d }) {
                    ChartType = OfficeChartType.AreaStacked,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Licenses", new[] { 19d, 25d, 31d, 34d }) {
                    ChartType = OfficeChartType.AreaStacked,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                stackedChart.SetSeriesFillColor("Services", OfficeColor.Parse("2563EB")).DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true });
                sheet.AddChart(OfficeChartType.AreaStacked100, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 18, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "100% Stacked Area", IncludeCachedData = true, HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartParts = wsPart.DrawingsPart!.ChartParts.ToList();
                Assert.Equal(2, chartParts.Count);
                var areaCharts = chartParts.Select(part => part.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!.GetFirstChild<C.AreaChart>()).ToList();
                var stackedChart = areaCharts.First(chart => chart?.Grouping?.Val?.Value == C.GroupingValues.Stacked);
                var percentChart = areaCharts.First(chart => chart?.Grouping?.Val?.Value == C.GroupingValues.PercentStacked);
                Assert.NotNull(stackedChart);
                Assert.Equal(2, stackedChart!.Elements<C.AreaChartSeries>().Count());
                Assert.Equal(2, stackedChart.Elements<C.AxisId>().Count());
                var series = stackedChart.Elements<C.AreaChartSeries>().First();
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                Assert.True(stackedChart.GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
                Assert.NotNull(percentChart);
                Assert.Equal(2, percentChart!.Elements<C.AreaChartSeries>().Count());
                Assert.Equal(2, percentChart.Elements<C.AxisId>().Count());
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_Area3DCharts_CanCreateAndUpdate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Area3D.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Volume");
                sheet.Cell(1, 1).Value("Month");
                sheet.Cell(1, 2).Value("Actual");
                sheet.Cell(1, 3).Value("Plan");
                sheet.Cell(2, 1).Value("Jan");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(2, 3).Value(12);
                sheet.Cell(3, 1).Value("Feb");
                sheet.Cell(3, 2).Value(16);
                sheet.Cell(3, 3).Value(18);
                sheet.Cell(4, 1).Value("Mar");
                sheet.Cell(4, 2).Value(21);
                sheet.Cell(4, 3).Value(24);
                var areaChart = sheet.AddChart(OfficeChartType.Area3D, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "3D Area", IncludeCachedData = true, HasHeaders = true });
                areaChart.UpdateData(new OfficeChartData(new[] { "Jan", "Feb", "Mar", "Apr" }, new[] { new OfficeSeries("Actual", new[] { 11d, 17d, 22d, 28d }) {
                    ChartType = OfficeChartType.Area3D,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }, new OfficeSeries("Plan", new[] { 13d, 19d, 25d, 31d }) {
                    ChartType = OfficeChartType.Area3D,
                    AxisGroup = OfficeChartAxisGroup.Primary
                } }));
                areaChart.SetSeriesFillColor("Actual", OfficeColor.Parse("2563EB")).DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true });
                sheet.AddChart(OfficeChartType.Area3DStacked, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 18, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "3D Stacked Area", IncludeCachedData = true, HasHeaders = true });
                sheet.AddChart(OfficeChartType.Area3DStacked100, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 35, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(340), Title = "3D 100% Stacked Area", IncludeCachedData = true, HasHeaders = true });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartParts = wsPart.DrawingsPart!.ChartParts.ToList();
                Assert.Equal(3, chartParts.Count);
                var plotAreas = chartParts.Select(part => part.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!).ToList();
                var standardChart = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.Area3DChart>()).First(chart => chart?.Grouping?.Val?.Value == C.GroupingValues.Standard);
                var stackedChart = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.Area3DChart>()).First(chart => chart?.Grouping?.Val?.Value == C.GroupingValues.Stacked);
                var percentChart = plotAreas.Select(plotArea => plotArea.GetFirstChild<C.Area3DChart>()).First(chart => chart?.Grouping?.Val?.Value == C.GroupingValues.PercentStacked);
                Assert.NotNull(standardChart);
                Assert.Equal(2, standardChart!.Elements<C.AreaChartSeries>().Count());
                Assert.Equal(3, standardChart.Elements<C.AxisId>().Count());
                Assert.NotNull(standardChart.GetFirstChild<C.GapDepth>());
                Assert.NotNull(plotAreas.First(plotArea => plotArea.GetFirstChild<C.Area3DChart>() == standardChart).GetFirstChild<C.SeriesAxis>());
                var series = standardChart.Elements<C.AreaChartSeries>().First();
                var valuesCache = series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>()!.GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)4, valuesCache.PointCount!.Val!.Value);
                Assert.Contains("2563EB", series.OuterXml, StringComparison.OrdinalIgnoreCase);
                Assert.True(standardChart.GetFirstChild<C.DataLabels>()!.GetFirstChild<C.ShowValue>()!.Val!.Value);
                Assert.NotNull(stackedChart);
                Assert.Equal(3, stackedChart!.Elements<C.AxisId>().Count());
                Assert.NotNull(percentChart);
                Assert.Equal(3, percentChart!.Elements<C.AxisId>().Count());
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_RecipeHelpers_CreateExpectedChartTypes()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.RecipeHelpers.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Dashboard");
                sheet.Cell(1, 1).Value("Month");
                sheet.Cell(1, 2).Value("Revenue");
                sheet.Cell(2, 1).Value("Jan");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(3, 1).Value("Feb");
                sheet.Cell(3, 2).Value(16);
                sheet.Cell(4, 1).Value("Mar");
                sheet.Cell(4, 2).Value(13);
                sheet.AddTable("A1:B4", hasHeaderRow: true, name: "RevenueData", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium9);
                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.Trend, Range = "A1:B4", Row = 1, Column = 5 });
                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.TopItems, Range = "A1:B4", Row = 18, Column = 5, Title = "Top Revenue" });
                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.Comparison, Range = "A1:B4", Row = 35, Column = 5, Title = "Revenue Variance" });
                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.KpiScorecard, Range = "A1:B4", Row = 52, Column = 5, Title = "Revenue KPI" });
                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.Contribution, Range = "A1:B4", Row = 69, Column = 5, Title = "Revenue Mix" });
                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.StatusBreakdown, Range = sheet.GetTableRange("RevenueData")!, Row = 86, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(320), Title = "Revenue Mix" });
                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.VarianceBridge, Range = sheet.GetTableRange("RevenueData")!, Row = 103, Column = 5, Width = OfficeLength.Pixels(720), Height = OfficeLength.Pixels(360), Title = "Revenue Bridge" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var charts = wsPart.DrawingsPart!.ChartParts.Select(part => part.ChartSpace.GetFirstChild<C.Chart>()!).ToList();
                var plotAreas = charts.Select(chart => chart.GetFirstChild<C.PlotArea>()!).ToList();
                Assert.Equal(7, plotAreas.Count);
                Assert.Contains(plotAreas, plotArea => plotArea.GetFirstChild<C.LineChart>() != null);
                Assert.Contains(plotAreas, plotArea => plotArea.GetFirstChild<C.DoughnutChart>() != null);
                Assert.Contains(plotAreas, plotArea => plotArea.Elements<C.BarChart>().Any(chart => chart.BarDirection?.Val?.Value == C.BarDirectionValues.Bar));
                Assert.Contains(plotAreas, plotArea => plotArea.Elements<C.BarChart>().Any(chart => chart.BarDirection?.Val?.Value == C.BarDirectionValues.Column));
                Assert.Contains(plotAreas, plotArea => plotArea.Elements<C.BarChart>().Any(chart => chart.BarDirection?.Val?.Value == C.BarDirectionValues.Column && chart.BarGrouping?.Val?.Value == C.BarGroupingValues.Stacked));
                Assert.Contains(charts, chart => chart.GetFirstChild<C.Legend>() == null && chart.GetFirstChild<C.PlotArea>()!.Elements<C.BarChart>().Any());
                Assert.Contains(plotAreas.SelectMany(plotArea => plotArea.Descendants<C.DataLabels>()), labels => labels.GetFirstChild<C.ShowCategoryName>()?.Val?.Value == true && labels.GetFirstChild<C.ShowPercent>()?.Val?.Value == true);
                Assert.Contains(plotAreas.SelectMany(plotArea => plotArea.Descendants<C.DataLabels>()), labels => labels.GetFirstChild<C.ShowValue>()?.Val?.Value == true && labels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value == C.DataLabelPositionValues.OutsideEnd);
                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_ExcelCharts_ChartLayoutPlacesRecipeChartsWithoutOverlap() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ChartLayout.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Dashboard");
                sheet.Cell(1, 1).Value("Status");
                sheet.Cell(1, 2).Value("Rules");
                sheet.Cell(2, 1).Value("High");
                sheet.Cell(2, 2).Value(5);
                sheet.Cell(3, 1).Value("Medium");
                sheet.Cell(3, 2).Value(3);
                sheet.AddTable("A1:B3", hasHeaderRow: true, name: "StatusData", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium4);

                ExcelChartGridLayout layout = sheet.ChartLayout(row: 12, column: 4, width: OfficeLength.Pixels(520), height: OfficeLength.Pixels(300));
                ExcelChartPlacement statusPlacement = layout.Next();
                ExcelChartPlacement contributionPlacement = layout.Next();

                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.StatusBreakdown, Range = "A1:B3", Row = statusPlacement.Row, Column = statusPlacement.Column, Width = statusPlacement.Width, Height = statusPlacement.Height });
                sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.Contribution, Range = "A1:B3", Row = contributionPlacement.Row, Column = contributionPlacement.Column, Width = contributionPlacement.Width, Height = contributionPlacement.Height });
                document.Save();

                Assert.Equal(12, statusPlacement.Row);
                Assert.Equal(4, statusPlacement.Column);
                Assert.Equal(12, contributionPlacement.Row);
                Assert.Equal(13, contributionPlacement.Column);
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var anchors = wsPart.DrawingsPart!.WorksheetDrawing!
                    .Elements<Xdr.OneCellAnchor>()
                    .ToList();

                Assert.Equal(2, anchors.Count);
                Assert.Equal("3", anchors[0].FromMarker!.ColumnId!.Text);
                Assert.Equal("12", anchors[1].FromMarker!.ColumnId!.Text);
                Assert.Equal(4953000L, anchors[0].Extent!.Cx!.Value);
                Assert.Equal(2857500L, anchors[0].Extent!.Cy!.Value);
                Assert.Equal(4953000L, anchors[1].Extent!.Cx!.Value);
                Assert.Equal(2857500L, anchors[1].Extent!.Cy!.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_PieOutsideEndDataLabelsArePreserved() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.PieOutsideEndLabels.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Pie");
                sheet.Cell(1, 1).Value("Status");
                sheet.Cell(1, 2).Value("Rules");
                sheet.Cell(2, 1).Value("High");
                sheet.Cell(2, 2).Value(5);
                sheet.Cell(3, 1).Value("Medium");
                sheet.Cell(3, 2).Value(3);

                sheet.AddChart(OfficeChartType.Pie, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(300), Title = "Status" })
                    .DataLabels(new OfficeChartDataLabelTemplate { ShowValue = false, ShowCategoryName = true, ShowSeriesName = false, ShowLegendKey = false, ShowPercent = true, Position = OfficeChartDataLabelPosition.OutsideEnd, NumberFormat = "0%" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                C.DataLabelPosition position = wsPart.DrawingsPart!.ChartParts
                    .SelectMany(part => part.ChartSpace.Descendants<C.DataLabelPosition>())
                    .Single();

                Assert.Equal(C.DataLabelPositionValues.OutsideEnd, position.Val!.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_PieBestFitDataLabelsArePreserved() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.PieBestFitLabels.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Pie");
                sheet.Cell(1, 1).Value("Status");
                sheet.Cell(1, 2).Value("Rules");
                sheet.Cell(2, 1).Value("High");
                sheet.Cell(2, 2).Value(5);
                sheet.Cell(3, 1).Value("Medium");
                sheet.Cell(3, 2).Value(3);

                sheet.AddChart(OfficeChartType.Pie, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(300), Title = "Status" })
                    .DataLabels(new OfficeChartDataLabelTemplate { ShowValue = false, ShowCategoryName = true, ShowSeriesName = false, ShowLegendKey = false, ShowPercent = true, Position = OfficeChartDataLabelPosition.BestFit, NumberFormat = "0%" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                C.DataLabelPosition position = wsPart.DrawingsPart!.ChartParts
                    .SelectMany(part => part.ChartSpace.Descendants<C.DataLabelPosition>())
                    .Single();

                Assert.Equal(C.DataLabelPositionValues.BestFit, position.Val!.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_SeriesStyling_Validates() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SeriesStyling.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3", "Q4" },
                    new[] {
                        new OfficeSeries("Revenue", new[] { 120d, 180d, 260d, 320d }),
                        new OfficeSeries("Costs", new[] { 85d, 94d, 132d, 150d })
                    });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Quarterly" });
                chart.SetSeriesFillColor(0, OfficeColor.Parse("2563EB"))
                    .SetSeriesLineColor(1, OfficeColor.Parse("F97316"), width: OfficeLength.Points(0.5));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var barSeries = chartPart.ChartSpace.Descendants<C.BarChartSeries>().First();
                var children = barSeries.ChildElements.Select(child => child.GetType()).ToList();

                Assert.True(
                    children.IndexOf(typeof(C.ChartShapeProperties)) < children.IndexOf(typeof(C.CategoryAxisData)),
                    "Series shape properties must be emitted before category/value data to satisfy the chart schema.");
                Assert.Contains("2563EB", chartPart.ChartSpace.OuterXml, StringComparison.OrdinalIgnoreCase);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_UpdateData() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Update.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Jan", "Feb" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });

                var chart = sheet.AddChart(OfficeChartType.Line, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Monthly" });

                var updated = new OfficeChartData(
                    new[] { "Jan", "Feb", "Mar" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d, 3d }) });

                chart.UpdateData(updated);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                var plotArea = chart.GetFirstChild<C.PlotArea>()!;
                var lineChart = plotArea.GetFirstChild<C.LineChart>()!;
                var series = lineChart.Elements<C.LineChartSeries>().First();
                var cache = series.GetFirstChild<C.Values>()!
                    .GetFirstChild<C.NumberReference>()!
                    .GetFirstChild<C.NumberingCache>()!;
                Assert.Equal((uint)3, cache.PointCount!.Val!.Value);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_UpdateData_NoHeaders_StartsBelowRow1() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Update.NoHeaders.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                sheet.SetValues(new[] {
                    (9, 1, (object)"sentinel"),
                    (9, 2, (object)"sentinel"),
                    (10, 1, (object)"A"),
                    (11, 1, (object)"B"),
                    (12, 1, (object)"C"),
                    (10, 2, (object)1d),
                    (11, 2, (object)2d),
                    (12, 2, (object)3d)
                });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A10:B12", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), HasHeaders = false, Title = "No Headers" });

                var updated = new OfficeChartData(
                    new[] { "D", "E", "F" },
                    new[] { new OfficeSeries("Series 1", new[] { 4d, 5d, 6d }) });

                chart.UpdateData(updated);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                Assert.Equal("sentinel", GetCellValue(spreadsheet, wsPart, "A9"));
                Assert.Equal("sentinel", GetCellValue(spreadsheet, wsPart, "B9"));
                Assert.Equal("D", GetCellValue(spreadsheet, wsPart, "A10"));
                Assert.Equal("E", GetCellValue(spreadsheet, wsPart, "A11"));
                Assert.Equal("F", GetCellValue(spreadsheet, wsPart, "A12"));
                Assert.Equal("4", GetCellValue(spreadsheet, wsPart, "B10"));
                Assert.Equal("5", GetCellValue(spreadsheet, wsPart, "B11"));
                Assert.Equal("6", GetCellValue(spreadsheet, wsPart, "B12"));

                var chartPart = wsPart.DrawingsPart!.ChartParts.Single();
                var seriesText = chartPart.ChartSpace.Descendants<C.BarChartSeries>().Single().GetFirstChild<C.SeriesText>()!;
                Assert.DoesNotContain(seriesText.ChildElements, child => child.LocalName == "strLit");
                Assert.Equal("Series 1", seriesText.GetFirstChild<C.NumericValue>()!.Text);

                OpenXmlValidator validator = new OpenXmlValidator();
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_ExcelCharts_UpdateData_WithQuotedBangSheetName() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Update.QuotedBangSheet.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Report!2026's");
                sheet.Cell(1, 1).Value("Month");
                sheet.Cell(1, 2).Value("Sales");
                sheet.Cell(2, 1).Value("Jan");
                sheet.Cell(3, 1).Value("Feb");
                sheet.Cell(2, 2).Value(1d);
                sheet.Cell(3, 2).Value(2d);

                var chart = sheet.AddChart(OfficeChartType.Line, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), HasHeaders = true, Title = "Monthly" });

                var updated = new OfficeChartData(
                    new[] { "Jan", "Feb", "Mar" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d, 3d }) });

                chart.UpdateData(updated);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = spreadsheet.WorkbookPart!;
                var hostSheet = workbookPart.Workbook.Sheets!.Elements<Sheet>()
                    .First(s => s.Name!.Value == "Report!2026's");
                var wsPart = (WorksheetPart)workbookPart.GetPartById(hostSheet.Id!);

                Assert.Equal("Jan", GetCellValue(spreadsheet, wsPart, "A2"));
                Assert.Equal("Feb", GetCellValue(spreadsheet, wsPart, "A3"));
                Assert.Equal("Mar", GetCellValue(spreadsheet, wsPart, "A4"));
                Assert.Equal("1", GetCellValue(spreadsheet, wsPart, "B2"));
                Assert.Equal("2", GetCellValue(spreadsheet, wsPart, "B3"));
                Assert.Equal("3", GetCellValue(spreadsheet, wsPart, "B4"));

                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var lineChart = plotArea.GetFirstChild<C.LineChart>()!;
                var series = lineChart.Elements<C.LineChartSeries>().First();
                string valuesFormula = series.GetFirstChild<C.Values>()!
                    .GetFirstChild<C.NumberReference>()!
                    .Formula!.Text!;
                Assert.Equal("'Report!2026''s'!$B$2:$B$4", valuesFormula);
            }
        }

        [Fact]
        public void Test_ExcelCharts_Scatter_CanCreateChart() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Scatter.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "1", "2", "3" },
                    new[] { new OfficeSeries("Series 1", new[] { 2d, 4d, 6d }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    } });

                sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Scatter" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;

                Assert.NotNull(plotArea.GetFirstChild<C.ScatterChart>());
                Assert.Equal(2, plotArea.Elements<C.ValueAxis>().Count());
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelCharts_Scatter_WritesNumericCategoriesToChartDataSheet() {
            const string chartDataSheetName = "OfficeIMO_ChartData";
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Scatter.NumericCategories.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "1", "2", "3" },
                    new[] { new OfficeSeries("Series 1", new[] { 2d, 4d, 6d }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    } });

                sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Scatter" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart chartHostSheet = spreadsheet.WorkbookPart!.WorksheetParts
                    .First(p => p.DrawingsPart?.ChartParts.Any() == true);
                var chartPart = chartHostSheet.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var scatter = plotArea.GetFirstChild<C.ScatterChart>()!;
                var series = scatter.Elements<C.ScatterChartSeries>().First();
                string formula = series.GetFirstChild<C.XValues>()!
                    .GetFirstChild<C.NumberReference>()!
                    .Formula!.Text!;

                int bang = formula.LastIndexOf('!');
                Assert.True(bang > 0);
                string sheetName = formula.Substring(0, bang).Trim().Trim('\'');
                Assert.Equal(chartDataSheetName, sheetName);

                string a1Range = formula.Substring(bang + 1).Replace("$", string.Empty);
                Assert.True(ExcelA1.TryParseRange(a1Range, out int r1, out int c1, out int r2, out int c2));
                Assert.Equal(c1, c2);

                var dataSheet = spreadsheet.WorkbookPart.Workbook.Sheets!
                    .OfType<Sheet>()
                    .First(s => s.Name?.Value == chartDataSheetName);
                var dataSheetPart = (WorksheetPart)spreadsheet.WorkbookPart.GetPartById(dataSheet.Id!);

                for (int r = r1; r <= r2; r++) {
                    string cellRef = $"{ExcelA1.ColumnIndexToLetters(c1)}{r}";
                    var cell = dataSheetPart.Worksheet.Descendants<Cell>()
                        .First(c => c.CellReference != null && c.CellReference.Value == cellRef);
                    Assert.NotEqual(CellValues.SharedString, cell.DataType?.Value);
                }
            }
        }

        [Fact]
        public void Test_ExcelCharts_ComboScatter_ValidatesWithOpenXmlValidator() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ComboScatter.Validation.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
                var sheet = document.AddSheet("Summary");

                var comboData = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3", "Q4" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10d, 20d, 25d, 30d }) {
                            ChartType = OfficeChartType.ColumnClustered,
                            AxisGroup = OfficeChartAxisGroup.Primary
                        },
                        new OfficeSeries("Trend", new[] { 12d, 18d, 28d, 35d }) {
                            ChartType = OfficeChartType.Line,
                            AxisGroup = OfficeChartAxisGroup.Secondary
                        }
                    });

                var comboChart = sheet.AddChart(OfficeChartType.ColumnClustered, comboData, new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 6, Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360), Title = "Sales vs Trend" });
                comboChart.ApplyStylePreset()
                          .SetSeriesMarker(1, OfficeChartMarkerShape.Circle, size: OfficeLength.Points(6), lineColor: OfficeColor.Parse("4472C4"));
                comboChart.ValueAxisNumberFormat("0.00", sourceLinked: false, axisGroup: OfficeChartAxisGroup.Secondary)
                          .SetSeriesDataLabels(1, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.Top, NumberFormat = "0.0" })
                          .SetSeriesDataLabels(1, new OfficeChartDataLabelTemplate { FontSize = OfficeLength.Points(9), TextColor = OfficeColor.Parse("1F4E79") })
                          .SetSeriesDataLabels(1, new OfficeChartDataLabelTemplate { FillColor = OfficeColor.Parse("FFFFFF"), LineColor = OfficeColor.Parse("1F4E79"), LineWidth = OfficeLength.Points(0.5) });
                comboChart.SetSeriesDataLabels(1, new OfficeChartDataLabelTemplate { ShowLeaderLines = true, LeaderLineColor = OfficeColor.Parse("1F4E79"), LeaderLineWidth = OfficeLength.Points(0.5) });
                comboChart.Legend(OfficeChartLegendPosition.Right)
                          .TitleTextStyle(fontSize: OfficeLength.Points(14), bold: true, color: OfficeColor.Parse("1F4E79"))
                          .LegendTextStyle(fontSize: OfficeLength.Points(9), color: OfficeColor.Parse("404040"))
                          .CategoryAxisTitle("Quarter")
                          .ValueAxisTitle("Revenue")
                          .CategoryAxisTitleTextStyle(fontSize: OfficeLength.Points(10), bold: true)
                          .ValueAxisLabelTextStyle(fontSize: OfficeLength.Points(9), color: OfficeColor.Parse("404040"))
                          .ValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75))
                          .CategoryAxisLabelRotation(45)
                          .ValueAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.Low);
                comboChart.CategoryAxisReverseOrder()
                          .ValueAxisScale(minimum: 0, maximum: 40, majorUnit: 10, minorUnit: 5);
                comboChart.ValueAxisCrossing(OfficeChartAxisCrossingPosition.Maximum)
                          .CategoryAxisCrossing(OfficeChartAxisCrossingPosition.Minimum)
                          .ValueAxisCrossBetween(OfficeChartAxisCrossBetween.Between)
                          .ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands USD", showLabel: true);
                comboChart.ChartAreaStyle(fillColor: OfficeColor.Parse("F2F2F2"), lineColor: OfficeColor.Parse("404040"), lineWidth: OfficeLength.Points(1))
                          .PlotAreaStyle(fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("BFBFBF"), lineWidth: OfficeLength.Points(0.75));
                comboChart.SetSeriesTrendline(1, new OfficeChartTrendline(OfficeChartTrendlineType.Linear, displayEquation: true, displayRSquared: true,
                    color: OfficeColor.Parse("A5A5A5"), width: OfficeLength.Points(1)));
                var labelTemplate = new OfficeChartDataLabelTemplate {
                    ShowValue = true,
                    Position = OfficeChartDataLabelPosition.Top,
                    NumberFormat = "0.0",
                    FontSize = OfficeLength.Points(9),
                    TextColor = OfficeColor.Parse("404040"),
                    Separator = " - "
                };
                comboChart.SetSeriesDataLabels(1, labelTemplate)
                          .SetSeriesDataLabels(1, 2, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.OutsideEnd, NumberFormat = "0.00" })
                          .SetSeriesDataLabels(1, 2, new OfficeChartDataLabelTemplate { Separator = " | " })
                          .SetSeriesDataLabels(1, 2, new OfficeChartDataLabelTemplate { FontSize = OfficeLength.Points(11), Bold = true, TextColor = OfficeColor.Parse("FF0000") });

                var scatterData = new OfficeChartData(
                    new[] { "1", "2", "3", "4" },
                    new[] { new OfficeSeries("Points", new[] { 2d, 4d, 3d, 5d }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    } });

                var scatterChart = sheet.AddChart(OfficeChartType.Scatter, scatterData, new OfficeIMO.Excel.ExcelChartOptions { Row = 22, Column = 6, Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360), Title = "Scatter Sample" });
                scatterChart.ScatterXAxisScale(minimum: 1, maximum: 10, majorUnit: 1, logScale: true);
                scatterChart.ScatterYAxisScale(minimum: 0, maximum: 6, majorUnit: 1);
                scatterChart.ScatterYAxisCrossing(OfficeChartAxisCrossingPosition.Minimum, crossesAt: 2d);

                var rangeCells = new List<(int Row, int Column, object Value)> {
                    (30, 1, "X"), (30, 2, "Y1"), (30, 3, "Y2"), (30, 4, "Size"),
                    (31, 1, 1d), (31, 2, 2d), (31, 3, 3d), (31, 4, 4d),
                    (32, 1, 2d), (32, 2, 4d), (32, 3, 2d), (32, 4, 5d),
                    (33, 1, 3d), (33, 2, 3d), (33, 3, 5d), (33, 4, 6d)
                };
                sheet.SetValues(rangeCells, null);

                sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("Series 1", "A31:A33", "B31:B33"),
                    new ExcelChartSeriesRange("Series 2", "A31:A33", "C31:C33")
                }),
                    new ExcelChartOptions { Row = 38, Column = 6, Title = "Scatter (Ranges)", Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360) });

                sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("Bubbles", "A31:A33", "B31:B33", "D31:D33")
                }),
                    new ExcelChartOptions { Row = 54, Column = 6, Title = "Bubble", Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360) });

                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                var errors = validator.Validate(spreadsheet).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));

                WorksheetPart worksheetPart = GetWorksheetPartWithCharts(spreadsheet);
                var lineChart = worksheetPart.DrawingsPart!.ChartParts
                    .SelectMany(part => part.ChartSpace.Descendants<C.LineChart>())
                    .First();
                var lineSeries = lineChart.Elements<C.LineChartSeries>().First();
                var pointLabel = lineSeries.GetFirstChild<C.DataLabels>()!
                    .Elements<C.DataLabel>()
                    .First(label => label.GetFirstChild<C.Index>()?.Val?.Value == 2U);
                Assert.Equal(
                    C.DataLabelPositionValues.Top,
                    pointLabel.GetFirstChild<C.DataLabelPosition>()!.Val!.Value);
            }

            if (IsWindowsPlatform()) {
                AssertWorkbookOpensViaExcelComWhenAvailable(filePath,
                    "Excel repaired the combo/scatter chart workbook. Line chart point labels must not emit outEnd positions.");
            }
        }

        [Fact]
        public void Test_ExcelCharts_Combo_WithSecondaryAxis() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Combo.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) {
                            ChartType = OfficeChartType.ColumnClustered,
                            AxisGroup = OfficeChartAxisGroup.Primary
                        },
                        new OfficeSeries("Trend", new[] { 12d, 18d, 28d }) {
                            ChartType = OfficeChartType.Line,
                            AxisGroup = OfficeChartAxisGroup.Secondary
                        }
                    });

                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Combo" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;

                Assert.NotNull(plotArea.GetFirstChild<C.BarChart>());
                Assert.NotNull(plotArea.GetFirstChild<C.LineChart>());
                Assert.Equal(2, plotArea.Elements<C.CategoryAxis>().Count());
                Assert.Equal(2, plotArea.Elements<C.ValueAxis>().Count());

                Assert.Contains(plotArea.Elements<C.CategoryAxis>(), ax => ax.AxisPosition?.Val != null && ax.AxisPosition.Val.Value == C.AxisPositionValues.Bottom);
                Assert.Contains(plotArea.Elements<C.CategoryAxis>(), ax => ax.AxisPosition?.Val != null && ax.AxisPosition.Val.Value == C.AxisPositionValues.Top);
                Assert.Contains(plotArea.Elements<C.ValueAxis>(), ax => ax.AxisPosition?.Val != null && ax.AxisPosition.Val.Value == C.AxisPositionValues.Left);
                Assert.Contains(plotArea.Elements<C.ValueAxis>(), ax => ax.AxisPosition?.Val != null && ax.AxisPosition.Val.Value == C.AxisPositionValues.Right);
            }
        }

        [Fact]
        public void Test_ExcelCharts_DuplicatePrimaryAxisReferenceDoesNotEscapeSnapshot() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.DuplicatePrimaryAxisReference.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                    new OfficeSeries("Sales", new[] { 10d, 20d }) {
                        ChartType = OfficeChartType.ColumnClustered,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Trend", new[] { 12d, 18d }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Secondary
                    }
                });
                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Combo" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                ChartPart chartPart = GetWorksheetPartWithCharts(spreadsheet).DrawingsPart!.ChartParts.First();
                C.PlotArea plot = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                C.BarChart primary = plot.GetFirstChild<C.BarChart>()!;
                uint primaryValueId = plot.Elements<C.ValueAxis>().Single(axis =>
                    axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left).AxisId!.Val!.Value;
                primary.Append(new C.AxisId { Val = primaryValueId });
                chartPart.ChartSpace.Save();
            }

            using var loaded = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            ExcelChart chart = Assert.Single(loaded.Sheets.Single(sheet => sheet.Name == "Summary").Charts);
            Assert.Null(Record.Exception(() => chart.TryGetSnapshot(out _)));
        }

        [Fact]
        public void Test_ExcelCharts_SeriesDataLabels_AndSecondaryAxisFormat() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SeriesLabels.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) {
                            ChartType = OfficeChartType.ColumnClustered,
                            AxisGroup = OfficeChartAxisGroup.Primary
                        },
                        new OfficeSeries("Trend", new[] { 12d, 18d, 28d }) {
                            ChartType = OfficeChartType.Line,
                            AxisGroup = OfficeChartAxisGroup.Secondary
                        }
                    });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Combo" });
                chart.ValueAxisNumberFormat("0.00", sourceLinked: false, axisGroup: OfficeChartAxisGroup.Secondary)
                     .SetSeriesDataLabels(1, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.Top, NumberFormat = "0.0" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;

                var secondaryAxis = plotArea.Elements<C.ValueAxis>()
                    .FirstOrDefault(ax => ax.AxisPosition?.Val != null && ax.AxisPosition.Val.Value == C.AxisPositionValues.Right);
                Assert.NotNull(secondaryAxis);
                Assert.Equal("0.00", secondaryAxis!.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);

                var lineSeries = plotArea.GetFirstChild<C.LineChart>()?
                    .Elements<C.LineChartSeries>()
                    .FirstOrDefault(series => series.GetFirstChild<C.Index>()?.Val?.Value == 1U);
                Assert.NotNull(lineSeries);

                var labels = lineSeries!.GetFirstChild<C.DataLabels>();
                Assert.NotNull(labels);
                Assert.Equal(C.DataLabelPositionValues.Top, labels!.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                Assert.Equal("0.0", labels.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_Scatter_FromRanges() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ScatterRanges.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.SetValues(new[] {
                    (1, 1, (object)"X"), (1, 2, "Y1"),
                    (2, 1, 1d), (2, 2, 2d),
                    (3, 1, 2d), (3, 2, 4d),
                    (4, 1, 3d), (4, 2, 6d)
                }, null);

                sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("Series 1", "A2:A4", "B2:B4")
                }),
                    new ExcelChartOptions { Column = 4, Title = "Scatter Ranges", Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320) });

                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartByName(spreadsheet, "Data");
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var scatterChart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.PlotArea>()!
                    .GetFirstChild<C.ScatterChart>()!;

                var series = scatterChart.Elements<C.ScatterChartSeries>().First();
                string? xFormula = series.GetFirstChild<C.XValues>()?
                    .GetFirstChild<C.NumberReference>()?
                    .Formula?.Text;
                string? yFormula = series.GetFirstChild<C.YValues>()?
                    .GetFirstChild<C.NumberReference>()?
                    .Formula?.Text;

                Assert.Equal("'Data'!A2:A4", xFormula);
                Assert.Equal("'Data'!B2:B4", yFormula);
            }
        }

        [Fact]
        public void Test_ExcelCharts_Bubble_FromRanges() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.BubbleRanges.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.SetValues(new[] {
                    (1, 1, (object)"X"), (1, 2, "Y"), (1, 3, "Size"),
                    (2, 1, 1d), (2, 2, 2d), (2, 3, 4d),
                    (3, 1, 2d), (3, 2, 3d), (3, 3, 5d),
                    (4, 1, 3d), (4, 2, 4d), (4, 3, 6d)
                }, null);

                sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("Bubbles", "A2:A4", "B2:B4", "C2:C4")
                }),
                    new ExcelChartOptions { Row = 8, Column = 4, Title = "Bubble Ranges", Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320) });

                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartByName(spreadsheet, "Data");
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var bubbleChart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.PlotArea>()!
                    .GetFirstChild<C.BubbleChart>()!;

                var series = bubbleChart.Elements<C.BubbleChartSeries>().First();
                string? sizeFormula = series.GetFirstChild<C.BubbleSize>()?
                    .GetFirstChild<C.NumberReference>()?
                    .Formula?.Text;

                Assert.Equal("'Data'!C2:C4", sizeFormula);
            }
        }

        [Fact]
        public void Test_ExcelCharts_DefaultStylePreset_Applied() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.StylePreset.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });

                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Styled" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                Assert.NotNull(chartPart.GetPartsOfType<ChartStylePart>().FirstOrDefault());
                Assert.NotNull(chartPart.GetPartsOfType<ChartColorStylePart>().FirstOrDefault());
                // The axis lines of the style, which Excel does not take from its part: 0.75 pt light gray, none beside the values.
                C.PlotArea plot = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.PlotArea!;
                Assert.Equal(9525, plot.GetFirstChild<C.CategoryAxis>()!.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!.Width!.Value);
                Assert.Equal(9525, plot.GetFirstChild<C.ValueAxis>()!.MajorGridlines!.ChartShapeProperties!.GetFirstChild<A.Outline>()!.Width!.Value);
                Assert.NotNull(plot.GetFirstChild<C.ValueAxis>()!.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!.GetFirstChild<A.NoFill>());
            }
        }

        [Fact]
        public void Test_ExcelCharts_AnotherStylePresetReplacesTheLinesOfTheFirst() {
            using var document = ExcelDocument.Create();
            document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
            var data = new OfficeChartData(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });
            ExcelChart chart = document.AddSheet("Summary").AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
            chart.SetValueAxisLine(lineColor: OfficeColor.Parse("00B050"));

            string Line(string color) => "<a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"" + color + "\"/></a:solidFill></a:ln>";
            string Entry(string name, string color) => "<cs:" + name + "><cs:lnRef idx=\"0\"/><cs:fillRef idx=\"0\"/><cs:effectRef idx=\"0\"/><cs:fontRef idx=\"minor\"/><cs:spPr>" + Line(color) + "</cs:spPr></cs:" + name + ">";
            string style = "<cs:chartStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" id=\"900\">" +
                Entry("categoryAxis", "C00000") + Entry("valueAxis", "0070C0") + "</cs:chartStyle>";
            chart.ApplyStylePreset(new ExcelChartStylePreset(style, "<cs:colorStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" meth=\"cycle\" id=\"10\"><a:schemeClr val=\"accent1\"/></cs:colorStyle>", 900, 10));

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(OfficeColor.Parse("C00000"), snapshot.Style!.CategoryAxisColor);
            Assert.Equal(OfficeColor.Parse("00B050"), snapshot.Style.ValueAxisColor);
        }

        [Fact]
        public void Test_ExcelCharts_StoredAxisLinesAreDrawnAndEditedInPlace() {
            using var created = ExcelDocument.Create();
            var data = new OfficeChartData(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });
            created.AddSheet("Summary").AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 })
                .SetCategoryAxisLine(lineColor: OfficeColor.Parse("C00000"), lineWidth: OfficeLength.Points(2));

            using var loaded = ExcelDocument.Load(new MemoryStream(created.ToBytes()));
            ExcelChart chart = Assert.Single(loaded.Sheets.SelectMany(sheet => sheet.Charts));
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(OfficeColor.Parse("C00000"), snapshot.Style!.CategoryAxisColor);
            Assert.Equal(OfficeLength.Points(2), snapshot.Style.CategoryAxisLineWidth);

            chart.SetCategoryAxisLine(lineColor: OfficeColor.Parse("00B050"));
            using SpreadsheetDocument saved = SpreadsheetDocument.Open(new MemoryStream(loaded.ToBytes()), false);
            C.CategoryAxis axis = GetWorksheetPartWithCharts(saved).DrawingsPart!.ChartParts.Single().ChartSpace.Descendants<C.CategoryAxis>().Single();
            Assert.Equal("00B050", Assert.Single(axis.Elements<C.ChartShapeProperties>()).Descendants<A.RgbColorModelHex>().Single().Val!.Value);
        }

        [Fact]
        public void Test_ExcelCharts_DataLabelTextStyle() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.LabelStyle.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Labels" });
                chart.SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowValue = true })
                     .SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { FontSize = OfficeLength.Points(12), Bold = true, TextColor = OfficeColor.Parse("FF0000"), FontFamily = "Calibri" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var series = plotArea.GetFirstChild<C.BarChart>()!.Elements<C.BarChartSeries>().First();
                var labels = series.GetFirstChild<C.DataLabels>()!;
                var textProps = labels.GetFirstChild<C.TextProperties>()!;
                var paragraph = textProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.Paragraph>()!;
                var runProps = paragraph.GetFirstChild<DocumentFormat.OpenXml.Drawing.ParagraphProperties>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.DefaultRunProperties>()!;

                Assert.Equal(1200, runProps.FontSize!.Value);
                Assert.True(runProps.Bold!.Value);
                Assert.Equal("Calibri", runProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.LatinFont>()?.Typeface);
                var fill = runProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>();
                Assert.Equal("FF0000", fill?.RgbColorModelHex?.Val?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_DataLabelShapeStyle() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.LabelShape.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Label Shapes" });
                chart.SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowValue = true })
                     .SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { FillColor = OfficeColor.Parse("FFFFCC"), LineColor = OfficeColor.Parse("000000"), LineWidth = OfficeLength.Points(1.5) });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var series = plotArea.GetFirstChild<C.BarChart>()!.Elements<C.BarChartSeries>().First();
                var labels = series.GetFirstChild<C.DataLabels>()!;
                var shapeProps = labels.GetFirstChild<C.ChartShapeProperties>()!;
                var fill = shapeProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>();
                var outline = shapeProps.GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>();

                Assert.Equal("FFFFCC", fill?.RgbColorModelHex?.Val?.Value);
                Assert.Equal("000000", outline?.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()?.RgbColorModelHex?.Val?.Value);
                Assert.Equal(19050, outline?.Width?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_DataLabelLeaderLines() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.LeaderLines.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });

                var chart = sheet.AddChart(OfficeChartType.Pie, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Leader Lines" });
                chart.SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowValue = true })
                     .SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowLeaderLines = true, LeaderLineColor = OfficeColor.Parse("000000"), LeaderLineWidth = OfficeLength.Points(1) });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var series = plotArea.GetFirstChild<C.PieChart>()!.Elements<C.PieChartSeries>().First();
                var labels = series.GetFirstChild<C.DataLabels>()!;
                var showLeaderLines = labels.GetFirstChild<C.ShowLeaderLines>();
                var leaderLines = labels.GetFirstChild<C.LeaderLines>();
                var outline = leaderLines?.GetFirstChild<C.ChartShapeProperties>()?.GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>();

                Assert.True(showLeaderLines?.Val?.Value ?? false);
                Assert.Equal("000000", outline?.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()?.RgbColorModelHex?.Val?.Value);
                Assert.Equal(12700, outline?.Width?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_TitleAndLegendTextStyle() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.TitleLegendStyle.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Styled" });
                chart.Legend(OfficeChartLegendPosition.Right)
                     .TitleTextStyle(fontSize: OfficeLength.Points(14), bold: true, color: OfficeColor.Parse("1F4E79"))
                     .LegendTextStyle(fontSize: OfficeLength.Points(9), italic: true, color: OfficeColor.Parse("404040"), fontFamily: "Calibri");
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

                var titleRunProps = chart.GetFirstChild<C.Title>()?
                    .GetFirstChild<C.ChartText>()?
                    .GetFirstChild<C.RichText>()?
                    .GetFirstChild<A.Paragraph>()?
                    .GetFirstChild<A.Run>()?
                    .GetFirstChild<A.RunProperties>();

                Assert.NotNull(titleRunProps);
                Assert.Equal(1400, titleRunProps!.FontSize!.Value);
                Assert.True(titleRunProps.Bold!.Value);
                var titleFill = titleRunProps.GetFirstChild<A.SolidFill>();
                Assert.Equal("1F4E79", titleFill?.RgbColorModelHex?.Val?.Value);

                var legendRunProps = chart.GetFirstChild<C.Legend>()?
                    .GetFirstChild<C.TextProperties>()?
                    .GetFirstChild<A.Paragraph>()?
                    .GetFirstChild<A.ParagraphProperties>()?
                    .GetFirstChild<A.DefaultRunProperties>();

                Assert.NotNull(legendRunProps);
                Assert.Equal(900, legendRunProps!.FontSize!.Value);
                Assert.True(legendRunProps.Italic!.Value);
                Assert.Equal("Calibri", legendRunProps.GetFirstChild<A.LatinFont>()?.Typeface);
                var legendFill = legendRunProps.GetFirstChild<A.SolidFill>();
                Assert.Equal("404040", legendFill?.RgbColorModelHex?.Val?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_AxisTitleAndLabelTextStyle() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.AxisTextStyle.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Axis Styles" });
                chart.CategoryAxisTitle("Quarter")
                     .ValueAxisTitle("Revenue")
                     .CategoryAxisTitleTextStyle(fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("006100"))
                     .ValueAxisTitleTextStyle(fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("006100"))
                     .CategoryAxisLabelTextStyle(fontSize: OfficeLength.Points(9), color: OfficeColor.Parse("404040"))
                     .ValueAxisLabelTextStyle(fontSize: OfficeLength.Points(9), italic: true, fontFamily: "Calibri");
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;

                var categoryAxis = plotArea.Elements<C.CategoryAxis>().First();
                var categoryTitleProps = categoryAxis.GetFirstChild<C.Title>()?
                    .GetFirstChild<C.ChartText>()?
                    .GetFirstChild<C.RichText>()?
                    .GetFirstChild<A.Paragraph>()?
                    .GetFirstChild<A.Run>()?
                    .GetFirstChild<A.RunProperties>();

                Assert.NotNull(categoryTitleProps);
                Assert.Equal(DefaultChartFontSize, categoryTitleProps!.FontSize!.Value);
                Assert.True(categoryTitleProps.Bold!.Value);

                var categoryLabelProps = categoryAxis.GetFirstChild<C.TextProperties>()?
                    .GetFirstChild<A.Paragraph>()?
                    .GetFirstChild<A.ParagraphProperties>()?
                    .GetFirstChild<A.DefaultRunProperties>();

                Assert.NotNull(categoryLabelProps);
                Assert.Equal(900, categoryLabelProps!.FontSize!.Value);

                var valueAxis = plotArea.Elements<C.ValueAxis>().First();
                var valueTitleProps = valueAxis.GetFirstChild<C.Title>()?
                    .GetFirstChild<C.ChartText>()?
                    .GetFirstChild<C.RichText>()?
                    .GetFirstChild<A.Paragraph>()?
                    .GetFirstChild<A.Run>()?
                    .GetFirstChild<A.RunProperties>();

                Assert.NotNull(valueTitleProps);
                Assert.Equal(DefaultChartFontSize, valueTitleProps!.FontSize!.Value);

                var valueLabelProps = valueAxis.GetFirstChild<C.TextProperties>()?
                    .GetFirstChild<A.Paragraph>()?
                    .GetFirstChild<A.ParagraphProperties>()?
                    .GetFirstChild<A.DefaultRunProperties>();

                Assert.NotNull(valueLabelProps);
                Assert.Equal(900, valueLabelProps!.FontSize!.Value);
                Assert.True(valueLabelProps.Italic!.Value);
                Assert.Equal("Calibri", valueLabelProps.GetFirstChild<A.LatinFont>()?.Typeface);
            }
        }

        [Fact]
        public void Test_ExcelCharts_AxisGridlinesRotationAndTicks() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.AxisGridlines.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Gridlines" });
                chart.ValueAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75))
                     .CategoryAxisLabelRotation(45)
                     .ValueAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.Low);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;

                var categoryAxis = plotArea.Elements<C.CategoryAxis>().First();
                var rotation = categoryAxis.GetFirstChild<C.TextProperties>()?
                    .GetFirstChild<A.BodyProperties>()?
                    .Rotation?.Value;
                Assert.Equal(2700000, rotation);

                var valueAxis = plotArea.Elements<C.ValueAxis>().First();
                var major = valueAxis.GetFirstChild<C.MajorGridlines>();
                var minor = valueAxis.GetFirstChild<C.MinorGridlines>();
                Assert.NotNull(major);
                Assert.NotNull(minor);

                var majorOutline = major!.GetFirstChild<C.ChartShapeProperties>()?
                    .GetFirstChild<A.Outline>();
                Assert.Equal("C0C0C0", majorOutline?.GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);
                Assert.Equal(9525, majorOutline?.Width?.Value);

                var tickPos = valueAxis.GetFirstChild<C.TickLabelPosition>();
                Assert.Equal(C.TickLabelPositionValues.Low, tickPos?.Val?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_AxisCrossingAndDisplayUnits() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.AxisCrossing.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Axis Crossing" });
                chart.ValueAxisCrossing(OfficeChartAxisCrossingPosition.Maximum)
                     .CategoryAxisCrossing(OfficeChartAxisCrossingPosition.Minimum)
                     .ValueAxisCrossBetween(OfficeChartAxisCrossBetween.Between)
                     .ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands USD", showLabel: true);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;

                var valueAxis = plotArea.Elements<C.ValueAxis>().First();
                Assert.Equal(C.CrossesValues.Maximum, valueAxis.GetFirstChild<C.Crosses>()?.Val?.Value);
                Assert.Equal(C.CrossBetweenValues.Between, valueAxis.GetFirstChild<C.CrossBetween>()?.Val?.Value);
                var displayUnits = valueAxis.GetFirstChild<C.DisplayUnits>();
                Assert.Equal(C.BuiltInUnitValues.Thousands, displayUnits?.GetFirstChild<C.BuiltInUnit>()?.Val?.Value);
                var displayLabel = displayUnits?.GetFirstChild<C.DisplayUnitsLabel>();
                Assert.NotNull(displayLabel);
                Assert.Equal("Thousands USD", displayLabel?.ChartText?.InnerText);

                var categoryAxis = plotArea.Elements<C.CategoryAxis>().First();
                Assert.Equal(C.CrossesValues.Minimum, categoryAxis.GetFirstChild<C.Crosses>()?.Val?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_AxisCrossingAtValue() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.AxisCrossingAt.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Axis Crossing At" });
                chart.ValueAxisCrossing(OfficeChartAxisCrossingPosition.AutoZero, crossesAt: 2.5);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;

                var valueAxis = plotArea.Elements<C.ValueAxis>().First();
                Assert.Equal(2.5d, (double?)valueAxis.GetFirstChild<C.CrossesAt>()?.Val?.Value);
                Assert.Null(valueAxis.GetFirstChild<C.Crosses>());
            }
        }

        [Fact]
        public void Test_ExcelCharts_ValueAxisScale() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.AxisScale.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Axis Scale" });
                chart.ValueAxisScale(minimum: 0, maximum: 100, majorUnit: 25, minorUnit: 5, reverseOrder: true);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var valueAxis = plotArea.Elements<C.ValueAxis>().First();
                var scaling = valueAxis.GetFirstChild<C.Scaling>();

                Assert.Equal(0d, (double?)scaling?.GetFirstChild<C.MinAxisValue>()?.Val?.Value);
                Assert.Equal(100d, (double?)scaling?.GetFirstChild<C.MaxAxisValue>()?.Val?.Value);
                Assert.Equal(C.OrientationValues.MaxMin, scaling?.GetFirstChild<C.Orientation>()?.Val?.Value);
                Assert.Equal(25d, (double?)valueAxis.GetFirstChild<C.MajorUnit>()?.Val?.Value);
                Assert.Equal(5d, (double?)valueAxis.GetFirstChild<C.MinorUnit>()?.Val?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_ScatterXAxisScale() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ScatterAxisScale.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "1", "2", "3", "4" },
                    new[] { new OfficeSeries("Points", new[] { 2d, 4d, 3d, 5d }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    } });

                var chart = sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Scatter Axis" });
                chart.ScatterXAxisScale(minimum: 1, maximum: 10, majorUnit: 1, logScale: true);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var xAxis = plotArea.Elements<C.ValueAxis>()
                    .First(ax => ax.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                var scaling = xAxis.GetFirstChild<C.Scaling>();

                Assert.Equal(1d, (double?)scaling?.GetFirstChild<C.MinAxisValue>()?.Val?.Value);
                Assert.Equal(10d, (double?)scaling?.GetFirstChild<C.MaxAxisValue>()?.Val?.Value);
                Assert.Equal(10d, (double?)scaling?.GetFirstChild<C.LogBase>()?.Val?.Value);
                Assert.Equal(1d, (double?)xAxis.GetFirstChild<C.MajorUnit>()?.Val?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_ScatterYAxisScale() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ScatterYAxisScale.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "1", "2", "3", "4" },
                    new[] { new OfficeSeries("Points", new[] { 2d, 4d, 3d, 5d }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    } });

                var chart = sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Scatter Axis" });
                chart.ScatterYAxisScale(minimum: 0, maximum: 6, majorUnit: 1);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var yAxis = plotArea.Elements<C.ValueAxis>()
                    .First(ax => ax.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
                var scaling = yAxis.GetFirstChild<C.Scaling>();

                Assert.Equal(0d, (double?)scaling?.GetFirstChild<C.MinAxisValue>()?.Val?.Value);
                Assert.Equal(6d, (double?)scaling?.GetFirstChild<C.MaxAxisValue>()?.Val?.Value);
                Assert.Equal(1d, (double?)yAxis.GetFirstChild<C.MajorUnit>()?.Val?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_ScatterXAxisCrossing_RejectsNonPositiveOnLogScale() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ScatterAxisCrossingLog.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "1", "2", "3" },
                    new[] { new OfficeSeries("Points", new[] { 2d, 4d, 3d }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    } });

                var chart = sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Scatter Crossing" });
                chart.ScatterXAxisScale(minimum: 1, maximum: 10, logScale: true);

                Assert.Throws<ArgumentOutOfRangeException>(() =>
                    chart.ScatterXAxisCrossing(OfficeChartAxisCrossingPosition.AutoZero, crossesAt: 0));
            }
        }

        [Fact]
        public void Test_ExcelCharts_ScatterYAxisCrossing() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.ScatterYAxisCrossing.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "1", "2", "3" },
                    new[] { new OfficeSeries("Points", new[] { 2d, 4d, 3d }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    } });

                var chart = sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Scatter Crossing" });
                chart.ScatterYAxisCrossing(OfficeChartAxisCrossingPosition.Minimum, crossesAt: 2d);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var yAxis = plotArea.Elements<C.ValueAxis>()
                    .First(ax => ax.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);

                Assert.Equal(2d, (double?)yAxis.GetFirstChild<C.CrossesAt>()?.Val?.Value);
                Assert.Null(yAxis.GetFirstChild<C.Crosses>());
            }
        }

        [Fact]
        public void Test_ExcelCharts_DataLabelTemplateAndPointOverrides() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.LabelTemplate.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Label Template" });
                var template = new OfficeChartDataLabelTemplate {
                    ShowValue = true,
                    Position = OfficeChartDataLabelPosition.Top,
                    NumberFormat = "0.0",
                    FontSize = OfficeLength.Points(9),
                    TextColor = OfficeColor.Parse("404040"),
                    Separator = " - ",
                    FillColor = OfficeColor.Parse("FFFFFF"),
                    LineColor = OfficeColor.Parse("000000"),
                    LineWidth = OfficeLength.Points(0.5)
                };
                chart.SetSeriesDataLabels(0, template)
                     .SetSeriesDataLabels(0, 1, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.OutsideEnd, NumberFormat = "0.00" })
                     .SetSeriesDataLabels(0, 1, new OfficeChartDataLabelTemplate { Separator = " | " })
                     .SetSeriesDataLabels(0, 1, new OfficeChartDataLabelTemplate { FontSize = OfficeLength.Points(11), Bold = true, TextColor = OfficeColor.Parse("FF0000") })
                     .SetSeriesDataLabels(0, 1, new OfficeChartDataLabelTemplate { FillColor = OfficeColor.Parse("FFFFCC"), LineColor = OfficeColor.Parse("000000"), LineWidth = OfficeLength.Points(1) });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var series = plotArea.GetFirstChild<C.BarChart>()!.Elements<C.BarChartSeries>().First();
                var labels = series.GetFirstChild<C.DataLabels>()!;
                Assert.True(labels.GetFirstChild<C.ShowValue>()?.Val?.Value ?? false);
                Assert.Equal(C.DataLabelPositionValues.Top, labels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                Assert.Equal(" - ", labels.GetFirstChild<C.Separator>()?.Text);

                var pointLabel = labels.Elements<C.DataLabel>()
                    .FirstOrDefault(l => l.GetFirstChild<C.Index>()?.Val?.Value == 1U);
                Assert.NotNull(pointLabel);
                Assert.Equal(C.DataLabelPositionValues.OutsideEnd, pointLabel!.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                Assert.Equal("0.00", pointLabel.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                Assert.Equal(" | ", pointLabel.GetFirstChild<C.Separator>()?.Text);

                var pointTextProps = pointLabel.GetFirstChild<C.TextProperties>()?
                    .GetFirstChild<A.Paragraph>()?
                    .GetFirstChild<A.ParagraphProperties>()?
                    .GetFirstChild<A.DefaultRunProperties>();
                Assert.Equal(DefaultChartFontSize, pointTextProps?.FontSize?.Value);
                Assert.True(pointTextProps?.Bold?.Value ?? false);
                Assert.Equal("FF0000", pointTextProps?.GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);

                var pointShape = pointLabel.GetFirstChild<C.ChartShapeProperties>();
                Assert.Equal("FFFFCC", pointShape?.GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);
                Assert.Equal("000000", pointShape?.GetFirstChild<A.Outline>()?
                    .GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_ImageExportStylesFollowSeriesIndexNotXmlOrder() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SeriesStyleIndexOrder.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] {
                        new OfficeSeries("First", new[] { 10d, 20d }),
                        new OfficeSeries("Second", new[] { 30d, 40d })
                    });

                ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Series Style Index" });
                chart.SetSeriesFillColor(0, OfficeColor.Parse("FF0000"))
                     .SetSeriesFillColor(1, OfficeColor.Parse("0000FF"));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                WorksheetPart worksheetPart = GetWorksheetPartWithCharts(spreadsheet);
                ChartPart chartPart = worksheetPart.DrawingsPart!.ChartParts.First();
                C.BarChartSeries[] series = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.PlotArea>()!
                    .GetFirstChild<C.BarChart>()!
                    .Elements<C.BarChartSeries>()
                    .ToArray();
                Assert.Equal(2, series.Length);
                series[0].GetFirstChild<C.Index>()!.Val = 1U;
                series[0].GetFirstChild<C.Order>()!.Val = 1U;
                series[1].GetFirstChild<C.Index>()!.Val = 0U;
                series[1].GetFirstChild<C.Order>()!.Val = 0U;
                chartPart.ChartSpace.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelChart chart = Assert.Single(document.Sheets.Single(sheet => sheet.Name == "Summary").Charts);
                Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
                Assert.Equal("0000FF", snapshot.Data.Series[0].Color?.ToRgbHex());
                Assert.Equal("FF0000", snapshot.Data.Series[1].Color?.ToRgbHex());
            }
        }

        [Fact]
        public void Test_ExcelCharts_SnapshotPreservesSparseCachedValuePointIndexes() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.SparseCachedValues.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) });

                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Sparse cache" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                WorksheetPart worksheetPart = GetWorksheetPartWithCharts(spreadsheet);
                ChartPart chartPart = worksheetPart.DrawingsPart!.ChartParts.First();
                C.NumberReference valueReference = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.PlotArea>()!
                    .GetFirstChild<C.BarChart>()!
                    .Elements<C.BarChartSeries>()
                    .First()
                    .GetFirstChild<C.Values>()!
                    .GetFirstChild<C.NumberReference>()!;
                valueReference.Formula!.Text = "Summary!#REF!";
                C.NumberingCache cache = valueReference.GetFirstChild<C.NumberingCache>()!;
                cache.PointCount!.Val = 3U;
                cache.RemoveAllChildren<C.NumericPoint>();
                cache.Append(
                    new C.NumericPoint(new C.NumericValue("10")) { Index = 0U },
                    new C.NumericPoint(new C.NumericValue("30")) { Index = 2U });
                chartPart.ChartSpace.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelChart chart = Assert.Single(document.Sheets.Single(sheet => sheet.Name == "Summary").Charts);
                Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

                double[] values = Assert.Single(snapshot.Data.Series).Values.ToArray();
                Assert.Equal(3, values.Length);
                Assert.Equal(10d, values[0]);
                Assert.True(double.IsNaN(values[1]));
                Assert.Equal(30d, values[2]);
            }
        }

        [Fact]
        public void Test_ExcelCharts_MissingValuesClearTheirCells() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 2).Value(5d);
            sheet.Cell(3, 2).Formula("IF(1=1,\"\",1)");

            sheet.WriteChartData(new OfficeChartData(new[] { "A", "B", "C" }, new[] { new OfficeSeries("Sales", new[] { double.NaN, double.NaN, 3d }) }));

            using var file = new MemoryStream();
            document.Save(file);
            file.Position = 0;
            using ExcelDocument loaded = ExcelDocument.Load(file);
            Assert.Null(loaded["Data"].Cell(2, 2).GetValue<double?>());
            Assert.False(loaded["Data"].HasFormulaCell(3, 2));
            Assert.Equal(3d, loaded["Data"].Cell(4, 2).GetValue<double>());
        }

        [Fact]
        public void Test_ExcelCharts_HorizontalSnapshotReadsNonAdjacentValueRowFromSeriesFormula() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.HorizontalNonAdjacentValues.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                sheet.Cell(1, 2).Value("Q1");
                sheet.Cell(1, 3).Value("Q2");
                sheet.Cell(1, 4).Value("Q3");
                sheet.Cell(2, 1).Value("Wrong row");
                sheet.Cell(2, 2).Value(999);
                sheet.Cell(2, 3).Value(999);
                sheet.Cell(2, 4).Value(999);
                sheet.Cell(3, 1).Value("Actual");
                sheet.Cell(3, 2).Value(10);
                sheet.Cell(3, 3).Value(20);
                sheet.Cell(3, 4).Value(30);

                var range = new ExcelChartDataRange(
                    "Summary",
                    startRow: 1,
                    startColumn: 1,
                    categoryCount: 3,
                    seriesCount: 1,
                    hasHeaderRow: true,
                    ExcelChartDataOrientation.Horizontal);
                sheet.AddChart(OfficeChartType.ColumnClustered, range, new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 1, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Non-adjacent row" });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                WorksheetPart worksheetPart = GetWorksheetPartWithCharts(spreadsheet);
                ChartPart chartPart = worksheetPart.DrawingsPart!.ChartParts.First();
                C.BarChartSeries series = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.PlotArea>()!
                    .GetFirstChild<C.BarChart>()!
                    .Elements<C.BarChartSeries>()
                    .First();

                series.GetFirstChild<C.SeriesText>()!
                    .GetFirstChild<C.StringReference>()!
                    .Formula!.Text = "Summary!$A$3";
                series.GetFirstChild<C.Values>()!
                    .GetFirstChild<C.NumberReference>()!
                    .Formula!.Text = "Summary!$B$3:$D$3";
                chartPart.ChartSpace.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelChart chart = Assert.Single(document.Sheets.Single(sheet => sheet.Name == "Summary").Charts);
                Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

                Assert.Equal(new[] { "Q1", "Q2", "Q3" }, snapshot.Data.Categories);
                OfficeSeries series = Assert.Single(snapshot.Data.Series);
                Assert.Equal("Actual", series.Name);
                Assert.Equal(new[] { 10d, 20d, 30d }, series.Values);
            }
        }

        [Fact]
        public void Test_ExcelCharts_SeriesTrendline() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.Trendline.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) });

                var chart = sheet.AddChart(OfficeChartType.Line, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Trendline" });
                chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Polynomial, order: 2,
                    displayEquation: true, displayRSquared: true, color: OfficeColor.Parse("FF0000"), width: OfficeLength.Points(1.5)));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var plotArea = chartPart.ChartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var series = plotArea.GetFirstChild<C.LineChart>()!.Elements<C.LineChartSeries>().First();
                var trendline = series.GetFirstChild<C.Trendline>();
                Assert.NotNull(trendline);

                var trendType = trendline!.GetFirstChild<C.TrendlineType>();
                Assert.Equal(C.TrendlineValues.Polynomial, trendType?.Val?.Value);
                Assert.Equal((int?)2, (int?)trendline.GetFirstChild<C.PolynomialOrder>()?.Val?.Value);
                Assert.True(trendline.GetFirstChild<C.DisplayEquation>()?.Val?.Value ?? false);
                Assert.True(trendline.GetFirstChild<C.DisplayRSquaredValue>()?.Val?.Value ?? false);

                var outline = trendline.GetFirstChild<C.ChartShapeProperties>()?
                    .GetFirstChild<A.Outline>();
                Assert.Equal("FF0000", outline?.GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);
                Assert.Equal(19050, outline?.Width?.Value);
            }
        }

        [Fact]
        public void Test_ExcelCharts_ChartAndPlotAreaStyle() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCharts.AreaStyle.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Summary");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d }) });

                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320), Title = "Area Style" });
                chart.ChartAreaStyle(fillColor: OfficeColor.Parse("F2F2F2"), lineColor: OfficeColor.Parse("404040"), lineWidth: OfficeLength.Points(1.25))
                     .PlotAreaStyle(fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("00B0F0"), lineWidth: OfficeLength.Points(0.5));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartWithCharts(spreadsheet);
                var chartPart = wsPart.DrawingsPart!.ChartParts.First();
                var chartSpace = chartPart.ChartSpace;

                var chartProps = chartSpace.GetFirstChild<C.ShapeProperties>();
                Assert.NotNull(chartProps);
                var chartFill = chartProps!.GetFirstChild<A.SolidFill>();
                var chartOutline = chartProps.GetFirstChild<A.Outline>();
                Assert.Equal("F2F2F2", chartFill?.RgbColorModelHex?.Val?.Value);
                Assert.Equal("404040", chartOutline?.GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);
                Assert.Equal((int)Math.Round(1.25d * 12700d), chartOutline?.Width?.Value);

                var plotArea = chartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                var plotProps = plotArea.GetFirstChild<C.ShapeProperties>();
                Assert.NotNull(plotProps);
                var plotFill = plotProps!.GetFirstChild<A.SolidFill>();
                var plotOutline = plotProps.GetFirstChild<A.Outline>();
                Assert.Equal("FFFFFF", plotFill?.RgbColorModelHex?.Val?.Value);
                Assert.Equal("00B0F0", plotOutline?.GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);
                Assert.Equal((int)Math.Round(0.5d * 12700d), plotOutline?.Width?.Value);
            }
        }

        private static string GetCellValue(SpreadsheetDocument document, WorksheetPart worksheetPart, string cellReference) {
            var cell = worksheetPart.Worksheet.Descendants<Cell>()
                .First(c => c.CellReference != null && c.CellReference.Value == cellReference);
            var value = cell.CellValue?.Text ?? string.Empty;
            if (cell.DataType != null && cell.DataType.Value == CellValues.SharedString) {
                var table = document.WorkbookPart?.SharedStringTablePart?.SharedStringTable;
                if (table != null && int.TryParse(value, out int id)) {
                    return table.ChildElements[id].InnerText;
                }
            }
            return value;
        }
    }
}