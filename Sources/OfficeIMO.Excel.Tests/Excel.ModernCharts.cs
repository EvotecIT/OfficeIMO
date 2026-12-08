using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ModernCharts_AuthorRoundTripMutatePreserveAndRemoveChartEx() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernCharts.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet dashboard = document.AddSheet("Dashboard");
                var data = new ExcelChartData(
                    new[] { "East", "West", "North" },
                    new[] { new ExcelChartSeries("Sales", new[] { 10d, 20d, 15d }) });
                ExcelModernChart chart = dashboard.AddModernChart(
                    data,
                    row: 2,
                    column: 3,
                    chartType: ExcelModernChartType.Funnel,
                    title: "Sales Funnel");
                chart.Name = "NativeFunnel";

                Assert.Equal(ExcelModernChartType.Funnel, chart.ChartType);
                Assert.Equal("Sales Funnel", chart.Title);
                Assert.NotNull(chart.DataRange);
                Assert.Single(dashboard.ModernCharts);
                Assert.Empty(dashboard.Charts);
                ExcelFeatureFinding charts = Assert.Single(document.InspectFeatures().FindFeatures("Charts"));
                Assert.Equal(1, charts.Count);
                ExcelSheet secondary = document.AddSheet("Secondary");
                ExcelModernChart secondChart = secondary.AddModernChart(
                    data,
                    row: 1,
                    column: 1,
                    chartType: ExcelModernChartType.Treemap);
                ExcelChartDataRange secondRange = secondChart.DataRange!;
                OfficeXmlNode chartSpace = Assert.Single(dashboard.WorksheetPart.FirstPartOfKind(ExcelPartKind.Drawings)
                    .PartsOfKind(ExcelPartKind.ExtendedChart)).Root;
                OfficeXmlNode importedExtension = chartSpace.CreateElement(
                    "http://schemas.microsoft.com/office/drawing/2014/chartex",
                    "extLst",
                    "cx");
                importedExtension.Append(importedExtension.CreateElement("urn:vendor:chart", "vendorState", "x"));
                chartSpace.Append(importedExtension);

                chart.Title("Updated Funnel")
                    .ChartType(ExcelModernChartType.Waterfall)
                    .SetPlacement(4, 5, OfficeLength.Pixels(700), OfficeLength.Pixels(400))
                    .UpdateData(new ExcelChartData(
                        new[] { "East", "West", "North", "South" },
                        new[] {
                            new ExcelChartSeries("Sales", new[] { 10d, 20d, 15d, 12d }),
                            new ExcelChartSeries("Plan", new[] { 11d, 18d, 16d, 13d })
                        }));
                Assert.Equal(ExcelModernChartType.Waterfall, chart.ChartType);
                Assert.Equal("Updated Funnel", chart.Title);
                Assert.Equal(4, chart.DataRange!.CategoryCount);
                Assert.Equal(2, chart.DataRange.SeriesCount);
                Assert.True(chart.DataRange.StartRow > secondRange.CategoryEndRow);
                Assert.Equal(
                    "East",
                    document[secondRange.SheetName].Cell(secondRange.CategoryStartRow, secondRange.CategoryStartColumn).GetValue<string>());
                using (SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document)) {
                    DrawingsPart drawings = snapshot.Worksheet("Dashboard").DrawingsPart!;
                    Assert.NotNull(drawings.ExtendedChartParts.Single().ChartSpace!.Descendants().FirstOrDefault(element =>
                        element.LocalName == "vendorState" && element.NamespaceUri == "urn:vendor:chart"));
                    Xdr.OneCellAnchor anchor = Assert.Single(drawings.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>());
                    Assert.Equal("4", anchor.FromMarker!.ColumnId!.Text);
                    Assert.Equal("3", anchor.FromMarker.RowId!.Text);
                }

                dashboard.InsertRows(2, 2);
                Assert.Equal("5", Assert.Single(dashboard.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!
                    .Elements<Xdr.OneCellAnchor>()).FromMarker!.RowId!.Text);
                var errors = document.StructuralFindings().ToArray();
                Assert.True(errors.Length == 0, string.Join(Environment.NewLine, errors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")));
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelSheet dashboard = document["Dashboard"];
                ExcelModernChart chart = Assert.Single(dashboard.ModernCharts);
                Assert.Equal("NativeFunnel", chart.Name);
                Assert.Equal(ExcelModernChartType.Waterfall, chart.ChartType);
                Assert.Equal("Updated Funnel", chart.Title);
                Assert.NotNull(chart.DataRange);
                chart.ChartType(ExcelModernChartType.Treemap);
                chart.UpdateData(new ExcelChartData(
                    new[] { "East", "West" },
                    new[] {
                        new ExcelChartSeries("Sales", new[] { 9d, 19d }),
                        new ExcelChartSeries("Plan", new[] { 10d, 20d })
                    }));
                Assert.Equal(ExcelModernChartType.Treemap, chart.ChartType);
                Assert.Equal(2, chart.DataRange!.CategoryCount);
                Assert.NotNull(dashboard.SdkWorksheetPart().DrawingsPart!.ExtendedChartParts.Single()
                    .ChartSpace!.Descendants().FirstOrDefault(element => element.LocalName == "vendorState"));
                chart.Remove();
                Assert.Empty(dashboard.ModernCharts);
                Assert.Null(dashboard.SdkWorksheetPart().DrawingsPart);
                Assert.Empty(document.StructuralFindings());
            }
        }

        [Theory]
        [InlineData(ExcelModernChartType.Funnel)]
        [InlineData(ExcelModernChartType.Waterfall)]
        [InlineData(ExcelModernChartType.BoxWhisker)]
        [InlineData(ExcelModernChartType.Treemap)]
        [InlineData(ExcelModernChartType.Sunburst)]
        public void Test_ModernCharts_AllSupportedLayoutsProduceNativeChartEx(ExcelModernChartType chartType) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Dashboard");
            ExcelModernChart chart = sheet.AddModernChart(
                new ExcelChartData(
                    new[] { "A", "B" },
                    new[] { new ExcelChartSeries("Value", new[] { 1d, 2d }) }),
                1,
                1,
                chartType);

            Assert.Equal(chartType, chart.ChartType);
            Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ExtendedChartParts);
            Assert.Empty(sheet.SdkWorksheetPart().DrawingsPart.ChartParts);
            var errors = document.StructuralFindings().ToArray();
            Assert.True(errors.Length == 0, string.Join(Environment.NewLine, errors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")));
        }

        [Fact]
        public void Test_ModernCharts_ImportedVisibleWorksheetDataIsInspectionOnly() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernCharts.ImportedVisibleData.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet visibleData = document.AddSheet("VisibleData");
                visibleData.Cell(1, 1).Value("Category");
                visibleData.Cell(1, 2).Value("Value");
                visibleData.Cell(2, 1).Value("Keep A");
                visibleData.Cell(2, 2).Value(10d);
                visibleData.Cell(3, 1).Value("Keep B");
                visibleData.Cell(3, 2).Value(20d);
                ExcelSheet dashboard = document.AddSheet("Dashboard");
                dashboard.AddModernChart(
                    new ExcelChartData(
                        new[] { "A", "B" },
                        new[] { new ExcelChartSeries("Value", new[] { 1d, 2d }) }),
                    1,
                    1,
                    ExcelModernChartType.Funnel);
                OfficeXmlNode chartSpace = Assert.Single(dashboard.WorksheetPart.FirstPartOfKind(ExcelPartKind.Drawings)
                    .PartsOfKind(ExcelPartKind.ExtendedChart)).Root;
                List<OfficeXmlNode> formulas = ElementsByLocalName(chartSpace, "f");
                Assert.Equal(2, formulas.Count);
                formulas[0].SetInnerText("VisibleData!$A$2:$A$3");
                formulas[1].SetInnerText("VisibleData!$B$2:$B$3");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelModernChart chart = Assert.Single(document["Dashboard"].ModernCharts);
                Assert.Null(chart.DataRange);
                Assert.Throws<InvalidOperationException>(() => chart.UpdateData(
                    new ExcelChartData(
                        new[] { "Changed" },
                        new[] { new ExcelChartSeries("Value", new[] { 99d }) })));
                Assert.Equal("Keep A", document["VisibleData"].Cell(2, 1).GetValue<string>());
                Assert.Equal(10d, document["VisibleData"].Cell(2, 2).GetValue<double>());
            }
        }

        [Fact]
        public void Test_ModernCharts_VisibleReservedSheetNameDoesNotCaptureAuthoredData() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernCharts.ReservedSheetCollision.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet reserved = document.AddSheet("OfficeIMO_ChartData");
                reserved.Cell(1, 1).Value("user data");
                ExcelSheet dashboard = document.AddSheet("Dashboard");
                ExcelModernChart chart = dashboard.AddModernChart(
                    new ExcelChartData(
                        new[] { "A", "B" },
                        new[] { new ExcelChartSeries("Value", new[] { 1d, 2d }) }),
                    1,
                    1,
                    ExcelModernChartType.Funnel);
                Assert.False(reserved.Hidden);
                Assert.Equal("user data", reserved.Cell(1, 1).GetValue<string>());
                Assert.NotEqual(reserved.Name, chart.DataRange!.SheetName);
                Assert.True(document[chart.DataRange.SheetName].Hidden);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelModernChart chart = Assert.Single(document["Dashboard"].ModernCharts);
                Assert.NotNull(chart.DataRange);
                chart.UpdateData(new ExcelChartData(
                    new[] { "Changed" },
                    new[] { new ExcelChartSeries("Value", new[] { 3d }) }));
                Assert.Equal("user data", document["OfficeIMO_ChartData"].Cell(1, 1).GetValue<string>());
                Assert.False(document["OfficeIMO_ChartData"].Hidden);
                Assert.Empty(document.StructuralFindings());
            }
        }
    }
}
