using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_InCellImage_RejectsInvalidAlternativeTextBeforeMutation() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Images");
            int workbookPartCount = document.WorkbookPartRoot.Parts.Count();

            Assert.Throws<ArgumentException>(() =>
                sheet.SetInCellImage(1, 1, TinyPng, altText: "Bad\u0001Text"));

            Assert.Equal(workbookPartCount, document.WorkbookPartRoot.Parts.Count());
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Null(snapshot.WorkbookPart.CellMetadataPart);
                Assert.Empty(snapshot.WorkbookPart.RdRichValueParts);
            }
            Assert.Empty(sheet.GetInCellImages());
        }

        [Fact]
        public void Test_QueryInspection_BoundsImportedConnectionMetadata() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            byte[] payload = Encoding.UTF8.GetBytes(
                "<connections>" + new string('x', ExcelDocument.MaximumWorkbookConnectionMetadataCharacters) + "</connections>");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                ExtendedPart part = package.WorkbookPart!.AddExtendedPart(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml",
                    "xml");
                using var stream = new MemoryStream(payload, writable: false);
                part.FeedData(stream);
            });

            Assert.Empty(document.GetQueryBackedTables());
            ExcelFeatureReport report = document.InspectFeatures();
            Assert.NotNull(report);
        }

        [Fact]
        public void Test_QueryBackedTable_ReusesPreservedConnectionPartLifecycle() {
            using var document = ExcelDocument.Create(new MemoryStream());
            document.AddSheet("Data");
            ExcelPackagePartInfo preserved = document.AddWorkbookConnectionMetadata(
                "<connections xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\">"
                + "<connection id=\"77\" name=\"Existing\" type=\"1\"/>"
                + "</connections>");

            ExcelQueryBackedTableInfo query = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "Orders",
                WorksheetName = "Data",
                TableName = "OrderResults",
                ColumnNames = new[] { "Id" }
            });

            // The authored connection goes into the preserved part: the workbook keeps one connections part under its relationship id.
            XDocument authored;
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                IdPartPair connectionPart = Assert.Single(
                    snapshot.WorkbookPart.Parts,
                    pair => pair.OpenXmlPart.RelationshipType.EndsWith("/connections", StringComparison.Ordinal));
                Assert.Equal(preserved.RelationshipId, connectionPart.RelationshipId);
                authored = LoadPartXml(connectionPart.OpenXmlPart);
            }
            Assert.Equal(2, authored.Descendants().Count(element => element.Name.LocalName == "connection"));
            Assert.Contains(document.GetQueryBackedTables(), item => item.ConnectionId == query.ConnectionId);

            Assert.True(document.RemoveQueryBackedTable(query.TableName));
            XDocument detached;
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                detached = LoadPartXml(snapshot.WorkbookPart.GetPartById(preserved.RelationshipId));
            }
            Assert.Single(detached.Descendants(), element => element.Name.LocalName == "connection");
            Assert.Contains(detached.Descendants(), element => element.Name.LocalName == "connection"
                && element.Attribute("id")?.Value == "77");
        }

        private static XDocument LoadPartXml(OpenXmlPart part) {
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            return XDocument.Load(stream);
        }
    }
}
