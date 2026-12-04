using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ModernChart_RejectsSeriesThatWouldOverflowTheBackingSheet() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Dashboard");
            var series = Enumerable.Repeat(
                new ExcelChartSeries("Value", new[] { 1d }),
                ExcelA1.MaxColumns).ToArray();
            var data = new ExcelChartData(new[] { "A" }, series);

            ArgumentException exception = Assert.Throws<ArgumentException>(() => sheet.AddModernChart(
                data,
                1,
                1,
                ExcelModernChartType.Funnel));

            Assert.Equal("data", exception.ParamName);
            Assert.Contains("column limit", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Empty(sheet.ModernCharts);
            Assert.Single(document.Sheets);
        }

        [Fact]
        public void Test_QueryBackedTable_RequiresResolvableConnectionMetadata() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "MissingConnection",
                WorksheetName = sheet.Name,
                TableName = "QueryResults",
                ColumnNames = new[] { "Value" }
            });
            SdkMarkupEdits.Edit<ConnectionsPart>(document, SdkMarkupEdits.WorkbookPart(document, OfficeIMO.Excel.OpenXml.ExcelPartKind.Connections),
                part => Assert.Single(part.Connections!.Elements<Connection>()).Remove());

            Assert.Empty(document.GetQueryBackedTables());
            ExcelFeatureFinding finding = Assert.Single(document.InspectFeatures()
                .FindFeatures("Connections and query tables"));
            Assert.Contains(finding.Details, detail =>
                detail.Contains("queryTable", StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void Test_ModernChart_UpdateDataPreservesSeriesFormattingAndIdentity() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Dashboard");
            ExcelModernChart chart = sheet.AddModernChart(
                new ExcelChartData(
                    new[] { "A", "B" },
                    new[] { new ExcelChartSeries("Original", new[] { 1d, 2d }) }),
                1,
                1,
                ExcelModernChartType.Funnel);
            string? uniqueId = null;
            SdkMarkupEdits.Edit<ExtendedChartPart>(document, sheet.WorksheetPart.Drawings.FirstPartOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.ExtendedChart), part => {
                Cx.Series originalSeries = Assert.Single(part.ChartSpace!.Descendants<Cx.Series>());
                uniqueId = originalSeries.GetAttribute("uniqueId", string.Empty).Value;
                var formatting = new Cx.ShapeProperties(
                    new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" }));
                originalSeries.InsertAfter(formatting, originalSeries.GetFirstChild<Cx.Text>());
            });
            Assert.False(string.IsNullOrEmpty(uniqueId));

            chart.UpdateData(new ExcelChartData(
                new[] { "A", "B" },
                new[] { new ExcelChartSeries("Updated", new[] { 3d, 4d }) }));

            ExtendedChartPart part = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ExtendedChartParts);
            Cx.Series updatedSeries = Assert.Single(part.ChartSpace!.Descendants<Cx.Series>());
            Assert.Single(updatedSeries.Elements<Cx.ShapeProperties>());
            Assert.Equal("FF0000", updatedSeries.GetFirstChild<Cx.ShapeProperties>()!
                .GetFirstChild<A.SolidFill>()!.GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
            Assert.Equal(uniqueId, updatedSeries.GetAttribute("uniqueId", string.Empty).Value);
            Assert.Equal("Updated", updatedSeries.Descendants<Cx.VXsdstring>().First().Text);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_TableResize_MapsSortReferencesToDataBoundaryAboveTotalsRow() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = created.AddSheet("Data");
            source.Cell(1, 1).SetValue("A");
            source.Cell(1, 2).SetValue("B");
            source.AddTable("A1:B4", true, "Sales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using ExcelDocument document = SdkMarkupEdits.EditTableAndLoad(created, "Data", authored => {
                authored.TotalsRowShown = true;
                authored.TotalsRowCount = 1U;
                authored.InsertBefore(new SortState(
                    new SortCondition { Reference = "A2:A3" }) {
                    Reference = "A1:B3"
                }, authored.TableColumns);
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.ResizeTable("Sales", "A1:B6");

            Table table = Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts).Table!;
            SortState sortState = table.GetFirstChild<SortState>()!;

            Assert.Equal("A1:B5", sortState.Reference!.Value);
            Assert.Equal("A2:A5", Assert.Single(sortState.Elements<SortCondition>()).Reference!.Value);
            Assert.Equal("A1:B5", table.GetFirstChild<AutoFilter>()!.Reference!.Value);

            sheet.ResizeTable("Sales", "A1:B4");

            table = Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts).Table!;
            sortState = table.GetFirstChild<SortState>()!;
            Assert.Equal("A1:B3", sortState.Reference!.Value);
            Assert.Equal("A2:A3", Assert.Single(sortState.Elements<SortCondition>()).Reference!.Value);
            Assert.Equal("A1:B3", table.GetFirstChild<AutoFilter>()!.Reference!.Value);
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}
