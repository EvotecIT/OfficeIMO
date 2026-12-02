using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralColumns_NormalizeCellsWithImplicitReferences() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Implicit");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(1, 2).SetValue("B");
            ExcelGridRow row = Assert.Single(sheet.GetWorksheetGridIncludingPendingCells().Rows);
            foreach (ExcelGridCell cell in row.Cells()) cell.Reference = null;

            ExcelStructuralMutationPlan plan = sheet.PlanInsertColumns(1);

            Assert.Equal(2, plan.AffectedCells);
            plan.Apply();
            Assert.Equal(new[] { "B1", "C1" }, row.Cells().Select(cell => cell.Reference).ToArray());
            Assert.Equal("A", sheet.Cell(1, 2).GetValue<string>());
            Assert.Equal("B", sheet.Cell(1, 3).GetValue<string>());
        }

        [Fact]
        public void Test_CellValueReplacement_ReclaimsOnlyExclusiveInCellImageAssets() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Images");
            sheet.SetInCellImage(1, 1, TinyPng, altText: "Exclusive");

            sheet.Cell(1, 1).SetValue("Replacement");

            using (var saved = SdkPackageSnapshot.Open(document)) {
                Assert.Empty(saved.WorkbookPart.RdRichValueParts);
                Assert.Null(saved.WorkbookPart.CellMetadataPart!.Metadata!.GetFirstChild<ValueMetadata>());
                Assert.DoesNotContain(saved.WorkbookPart.Parts.Select(pair => pair.OpenXmlPart).OfType<ExtendedPart>(),
                    part => part.RelationshipType.EndsWith("/richValueRel", StringComparison.Ordinal));
            }

            sheet.SetInCellImage(2, 1, TinyPng, altText: "Shared");
            sheet.Range("A2").CopyTo("B2");
            sheet.Cell(2, 1).SetValue("Detach one");

            ExcelInCellImage remaining = Assert.Single(sheet.GetInCellImages());
            Assert.Equal("B2", remaining.CellReference);
            Assert.Equal(TinyPng, remaining.Bytes);
            AssertRichImageGraphCounts(document, expected: 1);
        }

        [Fact]
        public void Test_InCellImage_RichValueRelationshipMetadataReadIsBounded() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Images").SetInCellImage(1, 1, TinyPng);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                ExtendedPart relationshipPart = package.WorkbookPart!.Parts
                    .Select(pair => pair.OpenXmlPart)
                    .OfType<ExtendedPart>()
                    .Single(part => part.RelationshipType.EndsWith("/richValueRel", StringComparison.Ordinal));
                using Stream stream = relationshipPart.GetStream(FileMode.Create, FileAccess.Write);
                byte[] block = Enumerable.Repeat((byte)' ', 8192).ToArray();
                for (int index = 0; index <= (16 * 1024 * 1024) / block.Length; index++) {
                    stream.Write(block, 0, block.Length);
                }
            });
            ExcelSheet sheet = document["Images"];

            InvalidDataException exception = Assert.Throws<InvalidDataException>(() => sheet.GetInCellImages());

            Assert.Contains("Rich-value relationship metadata", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_TableConnectionWithoutQueryPart_TargetsWorksheetParameterRemapping() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            ExcelQueryBackedTableInfo source = created.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "ImportedTableConnection",
                WorksheetName = "Data",
                TableName = "ImportedResults",
                ColumnNames = new[] { "Value" }
            });
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                TableDefinitionPart tablePart = Assert.Single(workbookPart.WorksheetParts.Single().TableDefinitionParts);
                QueryTablePart queryPart = Assert.Single(tablePart.QueryTableParts);
                tablePart.Table!.ConnectionId = source.ConnectionId;
                tablePart.DeletePart(queryPart);
                Assert.Equal(source.ConnectionId, tablePart.Table!.ConnectionId!.Value);
                Connection connection = workbookPart.ConnectionsPart!.Connections!
                    .Elements<Connection>().Single(item => item.Id?.Value == source.ConnectionId);
                connection.Append(new Parameters(new Parameter {
                    Name = "Input",
                    ParameterType = ParameterValues.Cell,
                    Cell = "A5"
                }) { Count = 1U });
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertColumnsTransactional(1);

            Assert.Equal("B5", ReadSavedConnectionParameterCell(document));
        }

        [Fact]
        public void Test_RemoveQueryBackedTable_PreservedTableDropsNativeBindingAttributes() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            ExcelQueryBackedTableInfo source = created.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "DetachConnection",
                WorksheetName = "Data",
                TableName = "DetachResults",
                ColumnNames = new[] { "First", "Second" }
            });
            using var document = SdkPackageSnapshot.EditAndLoad(created, package =>
                Assert.Single(package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts).Table!.ConnectionId = source.ConnectionId);
            ExcelSheet sheet = document["Data"];
            Table table = Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts).Table!;
            Assert.NotNull(table.ConnectionId);
            Assert.All(table.TableColumns!.Elements<TableColumn>(), column => Assert.NotNull(column.QueryTableFieldId));

            Assert.True(document.RemoveQueryBackedTable(source.TableName, preserveTable: true));

            Assert.Equal("A1:B1", sheet.GetTableRange(source.TableName));
            TableDefinitionPart savedTable = Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts);
            Assert.Null(savedTable.Table!.ConnectionId);
            Assert.All(savedTable.Table!.TableColumns!.Elements<TableColumn>(), column => Assert.Null(column.QueryTableFieldId));
            Assert.Empty(savedTable.QueryTableParts);
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}
