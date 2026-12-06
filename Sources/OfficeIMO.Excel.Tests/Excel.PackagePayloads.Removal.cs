using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private const string OleObjectsMarkupStart =
            "<x:oleObjects xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">";

        [Fact]
        public void RefusedPayloadRemovalLeavesItsReferencesInPlace() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            try {
                CreateWorkbookWithPayload(filePath, new byte[] { 1, 2, 3 }, id =>
                    OleObjectsMarkupStart + $"<x:oleObject progId=\"Package\" shapeId=\"1025\" r:id=\"{id}\" /></x:oleObjects>",
                    (worksheet, id) => {
                        var reference = new OpenXmlUnknownElement("v", "payloadReference", "urn:example:vendor");
                        reference.SetAttribute(new OpenXmlAttribute("r", "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships", id));
                        var list = new ExtensionList(new Extension(reference) { Uri = "{00000000-0000-0000-0000-000000000001}" });
                        worksheet.Append(list);
                    });

                using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                    string id = Assert.Single(document.GetEmbeddedPayloads()).Id;
                    Assert.Throws<InvalidOperationException>(() => document.RemoveEmbeddedPayload(id));
                    document.Save();
                }

                using SpreadsheetDocument saved = SpreadsheetDocument.Open(filePath, false);
                WorksheetPart sheet = saved.WorkbookPart!.WorksheetParts.Single();
                Assert.Single(sheet.EmbeddedPackageParts);
                Assert.Single(sheet.Worksheet.Descendants<OleObject>());
            } finally {
                TryDelete(filePath);
            }
        }

        private static void CreateWorkbookWithPayload(string filePath, byte[] payload, Func<string, string> oleObjects,
            Action<Worksheet, string>? afterOleObjects = null) {
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Payload").CellValue(1, 1, "Embedded");
                document.Save();
            }

            using SpreadsheetDocument package = SpreadsheetDocument.Open(filePath, true);
            WorksheetPart worksheetPart = package.WorkbookPart!.WorksheetParts.Single();
            EmbeddedPackagePart embeddedPart = worksheetPart.AddEmbeddedPackagePart(EmbeddedPackagePartType.Xlsx);
            using (var stream = new MemoryStream(payload, writable: false)) embeddedPart.FeedData(stream);
            string relationshipId = worksheetPart.GetIdOfPart(embeddedPart);
            worksheetPart.Worksheet.Append(new OleObjects(oleObjects(relationshipId)));
            afterOleObjects?.Invoke(worksheetPart.Worksheet, relationshipId);
            worksheetPart.Worksheet.Save();
        }
    }
}
