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
            using ExcelDocument original = ExcelDocument.Create();
            original.AddSheet("Results").AddChart(OfficeChartType.Pie,
                new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) }),
                new ExcelChartOptions { Row = 1, Column = 1 });

            string chartUri = string.Empty;
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
                var worksheet = package.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null);
                var chart = worksheet.DrawingsPart!.ChartParts.Single();
                chartUri = chart.Uri.OriginalString;
                if (addInternalHyperlink)
                    worksheet.AddHyperlinkRelationship(new Uri(chart.Uri.OriginalString, UriKind.Relative), isExternal: false);
            });
            Assert.Empty(document.ValidateDocument());
            using ExcelDocument broken = SdkPackageSnapshot.EditAndLoad(document, package => {
                var chart = package.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single();
                chart.ChartSpace.Descendants<DocumentFormat.OpenXml.Drawing.Charts.PlotArea>().Single().Remove();
                chart.ChartSpace.Save();
            });

            Assert.Contains(broken.ValidateDocument(), error => error.PartUri == chartUri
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
            Assert.Empty(document.ValidateDocument());

            string partUri = string.Empty;
            using ExcelDocument broken = SdkPackageSnapshot.EditAndLoad(document, package => {
                var part = GetWorksheetPartByName(package, "Data").TableDefinitionParts.Single();
                partUri = part.Uri.OriginalString;
                if (emptyCollection) part.Table!.TableColumns!.RemoveAllChildren();
                else part.Table!.TableColumns = null;
                part.Table.Save();
            });

            Assert.Contains(broken.ValidateDocument(), error => error.Id == "table-columns"
                && error.PartUri == partUri && error.Path == "/table/tableColumns");
            Assert.False(broken.DocumentIsValid);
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

            Assert.Empty(document.ValidateDocument());
            string partUri = string.Empty;
            using ExcelDocument broken = SdkPackageSnapshot.EditAndLoad(document, package => {
                var part = package.WorkbookPart!.WorksheetParts.Single()
                    .TableDefinitionParts.Single().QueryTableParts.Single();
                partUri = part.Uri.OriginalString;
                part.QueryTable!.Name = null;
                part.QueryTable.Save();
            });

            Assert.Contains(broken.ValidateDocument(), error => error.PartUri == partUri
                && error.Description.Contains("'name'", StringComparison.Ordinal));
        }
    }
}

