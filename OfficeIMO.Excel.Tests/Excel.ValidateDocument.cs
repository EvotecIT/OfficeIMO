using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ValidateDocument() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidateDocument.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Test");
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var errors = document.ValidateDocument();
                Assert.True(errors.Count == 0, Excel.FormatValidationErrors(errors));
                Assert.True(document.DocumentIsValid);
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ValidateDocument_ReportsMissingPlotAreaInCurrentChart(bool addInternalHyperlink) {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Results").AddChart(OfficeChartType.Pie,
                new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) }),
                new ExcelChartOptions { Row = 1, Column = 1 });

            var worksheet = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null);
            var chart = worksheet.DrawingsPart!.ChartParts.Single();
            if (addInternalHyperlink)
                worksheet.AddHyperlinkRelationship(new Uri(chart.Uri.OriginalString, UriKind.Relative), isExternal: false);
            Assert.Empty(document.ValidateDocument());
            chart.ChartSpace.Descendants<DocumentFormat.OpenXml.Drawing.Charts.PlotArea>().Single().Remove();

            Assert.Contains(document.ValidateDocument(), error => error.PartUri == chart.Uri.OriginalString
                && error.Description.Contains("plotArea", StringComparison.Ordinal));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ValidateDocument_ReportsTableWithoutColumnDefinitions(bool emptyCollection) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Heading");
            sheet.Cell(2, 1).SetValue(1);
            sheet.AddTable("A1:A2", true, "DataTable");
            var part = sheet.WorksheetPart.TableDefinitionParts.Single();
            Assert.Empty(document.ValidateDocument());

            if (emptyCollection) part.Table!.TableColumns!.RemoveAllChildren();
            else part.Table!.TableColumns = null;

            Assert.Contains(document.ValidateDocument(), error => error.Id == "table-columns"
                && error.PartUri == part.Uri.OriginalString && error.Path == "/table/tableColumns");
            Assert.False(document.DocumentIsValid);
        }

        [Fact]
        public void ValidateDocument_ReportsMissingNameInCurrentQueryTable() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "SalesQuery",
                CommandText = "select",
                WorksheetName = sheet.Name,
                StartCell = "B3",
                TableName = "SalesResults",
                ColumnNames = new[] { "Region", "Amount" }
            });

            var part = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single()
                .TableDefinitionParts.Single().QueryTableParts.Single();
            Assert.Empty(document.ValidateDocument());
            part.QueryTable!.Name = null;

            Assert.Contains(document.ValidateDocument(), error => error.PartUri == part.Uri.OriginalString
                && error.Description.Contains("'name'", StringComparison.Ordinal));
        }
    }
}

