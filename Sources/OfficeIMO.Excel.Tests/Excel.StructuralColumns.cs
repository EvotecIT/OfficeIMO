using System.Text;
using System.Xml.Linq;
using S = DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_StructuralColumns_PlanCommitRemapsCellsFormulasTablesAndSecurityRegions() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Region");
            sheet.Cell(1, 2).SetValue("Amount");
            sheet.Cell(1, 3).SetValue("Tax");
            sheet.Cell(2, 1).SetValue("EU");
            sheet.Cell(2, 2).SetValue(10);
            sheet.Cell(2, 3).SetValue(2);
            sheet.AddTable("A1:C2", true, "Sales", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(4, 1).SetFormula("SUM(Sales[Amount])+C2");
            sheet.Protect(new ExcelSheetProtectionOptions { Password = "secret" });
            sheet.SetAllowedEditRange("Inputs", new[] { "B2:C2" });
            sheet.AddIgnoredErrorRegion(new[] { "B2:C2" }, ExcelIgnoredErrorKind.NumberStoredAsText);

            ExcelStructuralMutationPlan plan = sheet.PlanInsertColumns(2);
            Assert.Equal("B:B", plan.SourceRange);
            Assert.Contains(plan.Impacts, impact => impact.Category == "tables");

            ExcelMutationResult result = plan.Apply();

            Assert.True(plan.IsApplied);
            Assert.True(result.PackageIsValid);
            ExcelTableInfo table = Assert.Single(document.GetTables());
            Assert.Equal("A1:D2", table.Range);
            Assert.Equal(4, table.Columns.Count);
            Assert.Equal("SUM(Sales[Amount])+D2", sheet.GetFormulaCells().Single().Formula);
            Assert.Equal(new[] { "C2:D2" }, Assert.Single(sheet.GetAllowedEditRanges()).Ranges);
            Assert.Equal(new[] { "C2:D2" }, Assert.Single(sheet.GetIgnoredErrorRegions()).Ranges);

            sheet.DeleteColumns(2);
            Assert.Equal("A1:C2", Assert.Single(document.GetTables()).Range);
            Assert.Equal("SUM(Sales[Amount])+C2", sheet.GetFormulaCells().Single().Formula);
            Assert.Equal(new[] { "B2:C2" }, Assert.Single(sheet.GetAllowedEditRanges()).Ranges);
        }

        [Fact]
        public void Test_StructuralColumns_RejectsDeletingEntireTableBeforeMutation() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(1, 2).SetValue("B");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(2, 2).SetValue(2);
            sheet.AddTable("A1:B2", true, "DataTable", ExcelTableStyle.TableStyleMedium2);

            Assert.Throws<InvalidOperationException>(() => sheet.PlanDeleteColumns(1, 2));
            Assert.Equal("A1:B2", Assert.Single(document.GetTables()).Range);
        }

        [Fact]
        public void Test_StructuralColumns_PlanRevalidatesNewTableBeforeApply() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(1, 2).SetValue("B");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(2, 2).SetValue(2);
            ExcelStructuralMutationPlan plan = sheet.PlanDeleteColumns(1, 2);
            sheet.AddTable("A1:B2", true, "DataTable", ExcelTableStyle.TableStyleMedium2);

            Assert.Throws<System.InvalidOperationException>(() => plan.Apply());
            Assert.Equal("A1:B2", Assert.Single(document.GetTables()).Range);
        }

        [Fact]
        public void Test_StructuralColumns_ResultUsesRevalidatedAffectedCellCount() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("One");
            ExcelStructuralMutationPlan plan = sheet.PlanInsertColumns(1);
            sheet.Cell(2, 1).SetValue("Two");
            sheet.Cell(3, 2).SetValue("Three");

            ExcelMutationResult result = plan.Apply();

            Assert.Equal(3, result.AffectedCells);
        }

        [Fact]
        public void Test_StructuralMutation_RollbackRestoresDeletedCalculationChain() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelPartRef chainPart = document.WorkbookPartRoot.AddNewPart(ExcelPartKind.CalculationChain);
            chainPart.Feed(Encoding.UTF8.GetBytes(new S.CalculationChain(
                new S.CalculationCell { CellReference = "A1", SheetId = 0 }).OuterXml));
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(_ => {
                document.WorkbookPartRoot.DeletePart(document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.CalculationChain));
                cancellation.Cancel();
            }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

            ExcelPartRef restoredPart = document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.CalculationChain);
            Assert.True(restoredPart.Exists);
            XElement restored = Assert.Single(StructuralPartXml(restoredPart).Root!.Elements(StructuralPartXml(restoredPart).Root!.Name.Namespace + "c"));
            Assert.Equal("A1", (string?)restored.Attribute("r"));
        }

        [Fact]
        public void Test_StructuralMutation_RollbackRestoresConnections() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelPartRef connectionsPart = document.WorkbookPartRoot.AddNewPart(ExcelPartKind.Connections);
            connectionsPart.Feed(Encoding.UTF8.GetBytes(new S.Connections(
                new S.Connection { Id = 1U, Name = "Original" }).OuterXml));
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(_ => {
                document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.Connections).Root.FirstChild.SetAttribute("name", "Changed");
                cancellation.Cancel();
            }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

            XDocument connections = StructuralPartXml(document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.Connections));
            Assert.Equal("Original", (string?)Assert.Single(connections.Root!.Elements()).Attribute("name"));
        }

        private static XDocument StructuralPartXml(ExcelPartRef part) {
            using var stream = new MemoryStream(part.ReadAllBytes());
            return XDocument.Load(stream);
        }

        [Fact]
        public void Test_StructuralColumns_InsertionPreservesHeadersAndRemapsFilterColumn() {
            using var created = ExcelDocument.Create();
            ExcelSheet createdSheet = created.AddSheet("Data");
            createdSheet.Cell(1, 1).SetValue("A");
            createdSheet.Cell(1, 2).SetValue("B");
            createdSheet.Cell(1, 3).SetValue("C");
            createdSheet.Cell(2, 1).SetValue(1);
            createdSheet.Cell(2, 2).SetValue(2);
            createdSheet.Cell(2, 3).SetValue(3);
            createdSheet.AddTable("A1:C2", true, "DataTable", ExcelTableStyle.TableStyleMedium2);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                S.AutoFilter tableFilter = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts).Table!.AutoFilter!;
                tableFilter.Append(new S.FilterColumn(new S.Filters { Blank = true }) { ColumnId = 1U });
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertColumns(2);

            Assert.Equal(new[] { "A", "Column2", "B", "C" }, Enumerable.Range(1, 4).Select(column => sheet.Cell(1, column).GetValue<string>()));
            Assert.Equal(2U, Assert.Single(Assert.Single(sheet.GetAutoFilters(), filter => filter.IsTableFilter).Columns).ColumnOffset);
        }

        [Fact]
        public void Test_StructuralColumns_DeletionInvalidatesRemovedStructuredColumn() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(1, 2).SetValue("B");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(2, 2).SetValue(2);
            sheet.AddTable("A1:B2", true, "DataTable", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(4, 1).SetFormula("SUM(DataTable[B])");

            sheet.DeleteColumns(2);

            Assert.Equal("SUM(#REF!)", Assert.Single(sheet.GetFormulaCells()).Formula);
        }

        [Fact]
        public void Test_StructuralColumns_RejectsPivotOutputIntersection()
        {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Category");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("A");
            sheet.Cell(2, 2).SetValue(1);
            sheet.AddPivotTable("A1:B2", "E5", options: new ExcelPivotTableOptions { RowFields = new[] { "Category" }, DataFields = new[] { new ExcelPivotDataField("Value", ExcelPivotDataFunction.Sum) } });
            Assert.Throws<System.InvalidOperationException>(() => sheet.PlanDeleteColumns(5));
            S.Location location = Assert.Single(sheet.SdkWorksheetPart().PivotTableParts).PivotTableDefinition!.Location!;
            Assert.Equal("E5", location.Reference!.Value.Split(':')[0]);
        }

        [Fact]
        public void Test_StructuralMutation_RollbackRemovesAddedImageRelationship() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            int baselineParts = sheet.WorksheetPart.Parts.Count();
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(_ => {
                sheet.AddImage(1, 1, new byte[] { 0x89, 0x50, 0x4E, 0x47 }, new OfficeIMO.Excel.ExcelImageOptions {
                    ContentType = "image/png",
                    Width = OfficeIMO.OfficeLength.Pixels(8),
                    Height = OfficeIMO.OfficeLength.Pixels(8)
                });
                cancellation.Cancel();
            }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

            Assert.Equal(baselineParts, sheet.WorksheetPart.Parts.Count());
            Assert.Empty(sheet.Images);
        }

        [Fact]
        public void Test_AutoFilter_RejectsColumnOffsetOutsideRange() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");

            ExcelAutoFilter filter = sheet.Range("A1:B2").AutoFilter();
            Assert.Throws<System.ArgumentOutOfRangeException>(() => filter.Column(2));
            Assert.Empty(Assert.Single(sheet.GetAutoFilters()).Columns);
        }
    }
}