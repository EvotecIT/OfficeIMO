using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_IgnoresNonlocalConsolidationSourcesDuringPreflight() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            source.AddSheet("Other");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                var otherSheetSource = new DataReference {
                    Sheet = "Other",
                    Reference = $"A{ExcelA1.MaxRows}"
                };
                var externalSource = new DataReference {
                    Id = "rIdExternal",
                    Sheet = "Data",
                    Reference = $"A{ExcelA1.MaxRows}"
                };
                Sheet entry = package.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().First(item => item.Name?.Value == "Data");
                ((WorksheetPart)package.WorkbookPart.GetPartById(entry.Id!.Value!)).Worksheet!.Append(
                    new DataConsolidate(
                        new DataReferences(otherSheetSource, externalSource) { Count = 2U }) {
                        Function = DataConsolidateFunctionValues.Sum
                    });
            });
            ExcelSheet data = document.GetSheet("Data");

            data.InsertRows(1);

            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            DataReference[] references = snapshot.Worksheet("Data").Worksheet!
                .Descendants<DataReference>().ToArray();
            Assert.Equal(2, references.Length);
            Assert.Equal($"A{ExcelA1.MaxRows}", references[0].Reference!.Value);
            Assert.Equal($"A{ExcelA1.MaxRows}", references[1].Reference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_RejectsDialogSheetVmlControls() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(2, 1).SetValue(1);
            using ExcelDocument document = LoadWithDialogSheetButton(source, "Data!$A$2");
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(2));

            Assert.Contains("form controls", exception.Message);
            Assert.Equal(1, sheet.Cell(2, 1).GetValue<int>());
        }

        [Fact]
        public void Test_StructuralRows_MaintainsCellSmartTagCollections() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            const string spreadsheetNamespace =
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                var tags = new OpenXmlUnknownElement(string.Empty, "cellSmartTags", spreadsheetNamespace);
                tags.SetAttribute(new OpenXmlAttribute(string.Empty, "count", string.Empty, "2"));
                var deletedTag = new OpenXmlUnknownElement(string.Empty, "cellSmartTag", spreadsheetNamespace);
                deletedTag.SetAttribute(new OpenXmlAttribute(string.Empty, "r", string.Empty, "A2"));
                var survivingTag = new OpenXmlUnknownElement(string.Empty, "cellSmartTag", spreadsheetNamespace);
                survivingTag.SetAttribute(new OpenXmlAttribute(string.Empty, "r", string.Empty, "A5"));
                tags.Append(deletedTag, survivingTag);
                package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(tags);
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.DeleteRows(2);

            XElement tags = Assert.Single(ReadCellSmartTagCollections(document));
            XElement survivingTag = Assert.Single(tags.Elements());
            Assert.Equal("1", (string?)tags.Attribute("count"));
            Assert.Equal("A4", (string?)survivingTag.Attribute("r"));

            sheet.DeleteRows(4);

            Assert.Empty(ReadCellSmartTagCollections(document));
        }

        [Fact]
        public void Test_StructuralRows_PreflightsVmlNoteAnchorOverflow() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(1, 1).SetValue("keep");
            sourceSheet.SetComment(1, 1, "Stationary note", author: "Tester");
            XNamespace excel = "urn:schemas-microsoft-com:office:excel";
            string originalAnchor = $"1, 0, {ExcelA1.MaxRows - 1}, 0, 3, 0, {ExcelA1.MaxRows}, 0";
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                VmlDrawingPart vmlPart = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts);
                XDocument vmlDocument;
                using (Stream stream = vmlPart.GetStream()) {
                    vmlDocument = XDocument.Load(stream);
                }
                vmlDocument.Descendants(excel + "Anchor").Single().Value = originalAnchor;
                using (Stream stream = vmlPart.GetStream(FileMode.Create, FileAccess.Write)) {
                    vmlDocument.Save(stream);
                }
            });
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(ExcelA1.MaxRows));

            Assert.Contains("note anchor", exception.Message);
            Assert.Equal("keep", sheet.Cell(1, 1).GetValue<string>());
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            using Stream unchangedStream = Assert.Single(snapshot.Worksheet("Data").VmlDrawingParts).GetStream();
            Assert.Equal(
                originalAnchor,
                XDocument.Load(unchangedStream).Descendants(excel + "Anchor").Single().Value);
        }

        [Fact]
        public void Test_StructuralRows_RejectsDeletionOfCellBackedConnectionParameter() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(5, 1).SetValue(1);
            using ExcelDocument document = LoadWithCellBackedConnection(source, "Data", "A5");
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(5));

            Assert.Contains("connection parameter", exception.Message);
            Parameters parameters = ReadConnectionParameters(document);
            Assert.Equal("A5", parameters.Elements<Parameter>().First().Cell!.Value);
            Assert.Equal(1, sheet.Cell(5, 1).GetValue<int>());
            Assert.Equal(1U, parameters.Count!.Value);
        }

        [Fact]
        public void Test_StructuralRows_RejectsDeletionOfPivotSourceHeader() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = CreatePivotSheet(document);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(1));

            Assert.Contains("header row", exception.Message);
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            WorksheetSource source = Assert.Single(
                snapshot.Worksheet(sheet.Name).PivotTableParts).PivotTableCacheDefinitionPart!
                .PivotCacheDefinition!.CacheSource!.WorksheetSource!;
            Assert.Equal("A1:B3", source.Reference!.Value);
            Assert.Equal("Region", sheet.Cell(1, 1).GetValue<string>());
        }

        /// <summary>The cellSmartTags elements in the first worksheet of the workbook's current saved package.</summary>
        private static XElement[] ReadCellSmartTagCollections(ExcelDocument document) {
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            XElement worksheet = XElement.Parse(snapshot.WorkbookPart.WorksheetParts.Single().Worksheet!.OuterXml);
            return worksheet.Descendants().Where(element => element.Name.LocalName == "cellSmartTags").ToArray();
        }
    }
}
