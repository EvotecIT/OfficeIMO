using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_PreflightsWorkbookConsolidationSources() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            original.AddSheet("Summary");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Summary").Worksheet.Append(
                    new DataConsolidate(
                        new DataReferences(new DataReference {
                            Sheet = "Data",
                            Reference = $"A{ExcelA1.MaxRows}"
                        }) { Count = 1U }) {
                        Function = DataConsolidateFunctionValues.Sum
                    }));
            ExcelSheet data = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => data.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            using var snapshot = SdkPackageSnapshot.Open(document);
            Assert.Equal($"A{ExcelA1.MaxRows}",
                Assert.Single(snapshot.Worksheet("Summary").Worksheet.Descendants<DataReference>()).Reference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_RemovesEmptyConsolidationSourceContainer() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(2, 1).SetValue(1);
            original.AddSheet("Summary");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Summary").Worksheet.Append(new DataConsolidate(
                    new DataReferences(
                        new DataReference {
                            Sheet = "Data",
                            Reference = "A2"
                        }) {
                        Count = 1U
                    }) {
                    Function = DataConsolidateFunctionValues.Sum
                }));
            ExcelSheet data = document["Data"];

            data.DeleteRows(2);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                DataConsolidate consolidate = Assert.Single(snapshot.Worksheet("Summary").Worksheet.Elements<DataConsolidate>());
                Assert.Null(consolidate.GetFirstChild<DataReferences>());
            }
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_RemovesScenariosWithoutInputs() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(2, 1).SetValue(1);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(
                    new Scenarios(
                        new Scenario(
                            new InputCells {
                                CellReference = "A2",
                                Val = "10"
                            }) {
                            Name = "Only",
                            Count = 1U
                        })));
            ExcelSheet sheet = document["Data"];

            sheet.DeleteRows(2);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Null(snapshot.Worksheet("Data").Worksheet.GetFirstChild<Scenarios>());
            }
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_RemovesEmptyRowBreakContainer() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 1).SetValue(1);
            sheet.AddManualRowPageBreak(2);

            sheet.DeleteRows(2);

            Assert.Null(sheet.SdkWorksheetPart().Worksheet.GetFirstChild<RowBreaks>());
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_RemovesEmptySparklineExtension() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(2, 2).SetValue(2);
            sheet.AddSparklines("A2:B2", "C2");

            sheet.DeleteRows(2);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Worksheet worksheet = snapshot.Worksheet("Data").Worksheet;
                Assert.Empty(worksheet.Descendants<X14.Sparkline>());
                Assert.Empty(worksheet.Descendants<X14.SparklineGroup>());
                Assert.Empty(worksheet.Descendants<X14.SparklineGroups>());
            }
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_RemapsWebPublishedRanges() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(5, 1).SetValue(1);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                package.WorkbookPart!.Workbook.Append(new WebPublishItems(new WebPublishItem {
                    Id = 1U,
                    DivId = "Data_1",
                    SourceType = WebSourceValues.Range,
                    SourceObject = "Data",
                    SourceRef = "A5:B6",
                    DestinationFile = "published.htm"
                }) { Count = 1U }));
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(5);

            // webPublishItems is a worksheet element, so the SDK reads it under the workbook as unknown markup.
            using var snapshot = SdkPackageSnapshot.Open(document);
            OpenXmlElement items = Assert.Single(snapshot.WorkbookPart.Workbook.ChildElements, element => element.LocalName == "webPublishItems");
            OpenXmlElement item = Assert.Single(items.ChildElements, element => element.LocalName == "webPublishItem");
            Assert.Equal("A6:B7", item.GetAttributes().Single(attribute => attribute.LocalName == "sourceRef").Value);
            Assert.Equal("1", items.GetAttributes().Single(attribute => attribute.LocalName == "count").Value);
        }

        [Fact]
        public void Test_StructuralRows_RemapsCellSmartTagReferences() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(5, 1).SetValue(1);
            const string spreadsheetNamespace =
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                var tags = new OpenXmlUnknownElement(string.Empty, "smartTags", spreadsheetNamespace);
                var tag = new OpenXmlUnknownElement(string.Empty, "cellSmartTag", spreadsheetNamespace);
                tag.SetAttribute(new OpenXmlAttribute(string.Empty, "r", string.Empty, "A5"));
                tags.Append(tag);
                GetWorksheetPartByName(package, "Data").Worksheet.Append(tags);
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(5);

            using var snapshot = SdkPackageSnapshot.Open(document);
            OpenXmlElement tag = Assert.Single(snapshot.Worksheet("Data").Worksheet.Descendants(),
                element => element.LocalName == "cellSmartTag" && element.NamespaceUri == spreadsheetNamespace);
            OpenXmlAttribute reference = tag.GetAttributes()
                .Single(attribute => attribute.LocalName == "r");
            Assert.Equal("A6", reference.Value);
        }
    }
}
