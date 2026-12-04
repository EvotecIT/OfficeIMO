using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void RefreshOnOpenPersistsStrictSpellingForPivotCacheRelationships() {
            string path = Path.Combine(_directoryWithFiles, "Refresh.StrictPivotRelationship.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Name");
                sheet.Cell(1, 2).SetValue("Amount");
                sheet.Cell(2, 1).SetValue("East");
                sheet.Cell(2, 2).SetValue(10);
                sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
                    RowFields = new[] { "Name" },
                    DataFields = new[] { new ExcelPivotDataField("Amount") },
                    RefreshOnOpen = false,
                    SaveSourceData = true
                });
                document.Save();
            }

            const string entryName = "xl/_rels/workbook.xml.rels";
            const string transitional = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition";
            const string strict = "http://purl.oclc.org/ooxml/officeDocument/relationships/pivotCacheDefinition";
            XDocument relationships;
            using (var archive = System.IO.Compression.ZipFile.OpenRead(path))
            using (var entry = archive.GetEntry(entryName)!.Open()) relationships = XDocument.Load(entry);
            Assert.Single(relationships.Root!.Elements(), item => (string?)item.Attribute("Type") == transitional)
                .SetAttributeValue("Type", strict);
            File.WriteAllBytes(path, PackageEntries.Replace(File.ReadAllBytes(path), entryName,
                System.Text.Encoding.UTF8.GetBytes(relationships.ToString(SaveOptions.DisableFormatting)), ignoreCase: true));

            using (var document = ExcelDocument.Load(path)) {
                Assert.True(document.IsPackageDeferred);
                var result = document.SetRefreshOnOpen(connections: false, savePivotSourceData: false);
                Assert.Equal(1, result.PivotCacheCount);
                Assert.True(document.IsPackageDeferred);
                document.Save();
            }

            using var reopened = SpreadsheetDocument.Open(path, false);
            var cache = Assert.Single(reopened.WorkbookPart!.PivotTableCacheDefinitionParts).PivotCacheDefinition!;
            Assert.True(cache.RefreshOnLoad!.Value);
            Assert.False(cache.SaveData!.Value);
        }

        [Fact]
        public void Test_ExcelRefreshOnOpen_UpdatesPivotCachesAndConnections()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelRefreshOnOpen.PivotConnections.xlsx");
            const string connectionXml =
                "<connections xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\">" +
                "<connection id=\"1\" name=\"SalesConnection\" type=\"5\" refreshedVersion=\"7\"/>" +
                "<extLst><ext uri=\"urn:officeimo:test:refresh\"><v:connection xmlns:v=\"urn:officeimo:test:refresh\"/></ext></extLst>" +
                "</connections>";
            using (var document = ExcelDocument.Create(filePath))
            {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Region");
                sheet.Cell(1, 2).SetValue("Sales");
                sheet.Cell(2, 1).SetValue("East");
                sheet.Cell(2, 2).SetValue(10);
                sheet.Cell(3, 1).SetValue("West");
                sheet.Cell(3, 2).SetValue(20);
                sheet.AddPivotTable("A1:B3", "E2", options: new ExcelPivotTableOptions { RefreshOnOpen = false, SaveSourceData = true, Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales") } });
                document.AddWorkbookConnectionMetadata(connectionXml);
                ExcelRefreshOnOpenResult result = document.SetRefreshOnOpen(savePivotSourceData: false);
                Assert.True(result.Enabled);
                Assert.Equal(1, result.PivotCacheCount);
                Assert.Equal(1, result.ConnectionCount);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                var cacheDefinition = spreadsheet.WorkbookPart!.PivotTableCacheDefinitionParts.Single().PivotCacheDefinition!;
                Assert.True(cacheDefinition.RefreshOnLoad!.Value);
                Assert.False(cacheDefinition.SaveData!.Value);
                string connectionText = ReadSinglePackagePartText(spreadsheet.WorkbookPart!, "connections");
                XDocument connections = XDocument.Parse(connectionText);
                XNamespace spreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                XNamespace vendorNamespace = "urn:officeimo:test:refresh";
                XElement connection = Assert.Single(connections.Descendants(spreadsheetNamespace + "connection"));
                Assert.Equal("1", connection.Attribute("refreshOnLoad")?.Value);
                Assert.Null(Assert.Single(connections.Descendants(vendorNamespace + "connection")).Attribute("refreshOnLoad"));
            }
        }

        [Fact]
        public void Test_ExcelRefreshOnOpen_UpdatesTypedConnectionsAndAllocatesNextConnectionId() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelRefreshOnOpen.TypedConnections.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Data");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                ConnectionsPart connectionsPart = spreadsheet.WorkbookPart!.AddNewPart<ConnectionsPart>();
                connectionsPart.Connections = new Connections(
                    new Connection { Id = 1U, Name = "ExistingOne", Type = 5, RefreshedVersion = 7 },
                    new Connection { Id = 2U, Name = "ExistingTwo", Type = 5, RefreshedVersion = 7 });
                connectionsPart.Connections.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                Assert.True(document.IsPackageDeferred);
                document["Data"].Cell(7, 3).SetValue("Pending");
                ExcelRefreshOnOpenResult refresh = document.SetRefreshOnOpen(pivotTables: false, connections: true);
                Assert.Equal(2, refresh.ConnectionCount);
                Assert.True(document.IsPackageDeferred);

                ExcelPowerQueryMetadataResult metadata = document.AddPowerQueryMetadata(new ExcelPowerQueryMetadataOptions {
                    Name = "AddedQuery",
                    WorksheetName = "Data",
                    CommandText = "let Source = Excel.CurrentWorkbook() in Source",
                    RefreshOnOpen = true
                });
                Assert.Equal(3U, metadata.ConnectionId);
                document.Save();
            }

            using (var reopened = ExcelDocument.Load(filePath)) {
                Assert.Equal("Pending", reopened["Data"].Cell(7, 3).GetValue<string>());
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                ConnectionsPart connectionsPart = spreadsheet.WorkbookPart!.GetPartsOfType<ConnectionsPart>()
                    .First(part => part.Connections?.Elements<Connection>().Any(connection => connection.Name?.Value == "ExistingOne") == true);
                Assert.All(connectionsPart.Connections!.Elements<Connection>(), connection => Assert.True(connection.RefreshOnLoad!.Value));
                Assert.DoesNotContain(spreadsheet.WorkbookPart!.Parts.Select(pair => pair.OpenXmlPart), part => part is ExtendedPart && part.ContentType.IndexOf("connections", StringComparison.OrdinalIgnoreCase) >= 0);

                XElement addedConnection = EnumerateWorkbookConnectionXml(spreadsheet.WorkbookPart!)
                    .Select(XDocument.Parse)
                    .SelectMany(document => document.Descendants().Where(element => element.Name.LocalName == "connection"))
                    .Single(element => element.Attribute("name")?.Value == "AddedQuery");
                Assert.Equal("3", addedConnection.Attribute("id")?.Value);
            }
        }
    }
}