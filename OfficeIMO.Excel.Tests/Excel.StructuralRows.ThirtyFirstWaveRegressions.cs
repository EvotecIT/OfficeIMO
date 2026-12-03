using System.Xml.Linq;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesUnchangedFormulaRecalculation() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).SetFormula("1+1");
            ExcelGridFormula formula = Assert.Single(ExcelWorksheetScan.CellFormulas(summary.GetOrCreateSheetData()));
            formula.CalculateCell = null;

            ExcelRowMutationPlan plan = data.PlanInsertRows(100);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(1, formulas.ItemCount);

            plan.Apply();

            Assert.True(formula.CalculateCell);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesPendingUnchangedFormulaRecalculation() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet summary = document.AddSheet("Summary");
            for (int column = 1; column <= 128; column++) {
                summary.Cell(1, column).SetValue(column);
            }
            summary.Cell(1, 129).SetFormula("1+1");
            Assert.True(document.HasPendingDirectCellValues);
            ExcelSheet data = AddWorksheetWithoutMaterializingPending(
                document,
                "Data");

            ExcelRowMutationPlan plan = data.PlanInsertRows(100);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(1, formulas.ItemCount);

            plan.Apply();

            ExcelGridFormula formula = Assert.Single(ExcelWorksheetScan.CellFormulas(summary.GetWorksheetGridIncludingPendingCells()));
            Assert.True(formula.CalculateCell);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIgnoresUnchangedHyperlinksAndTables() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Name");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("One");
            sheet.Cell(2, 2).SetValue(1);
            sheet.SetInternalLink(3, 1, sheet, "A1", display: "Top");
            sheet.AddTable(
                "A1:B2",
                hasHeader: true,
                name: "DataTable",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(100);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "hyperlinks");
            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "tables");
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIgnoresUnchangedPivotOutputAndSource() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = CreatePivotSheet(document);

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(100);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "pivots");
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesImplicitRowsNormalizedAboveBoundary() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Value");
            ExcelGridRow row = Assert.Single(sheet.GetWorksheetGridIncludingPendingCells().Rows);
            row.RowIndex = null;

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(100);

            ExcelMutationImpact rows = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "worksheet-rows");
            Assert.Equal(1, rows.ItemCount);
            plan.Apply();
            Assert.Equal(1U, row.RowIndex);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesIndependentCommentVmlAnchorMove() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.SetComment("A1", "Anchored note");
            string before = ReadSingleVmlDrawing(sheet);

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(3);

            ExcelMutationImpact comments = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "comments");
            Assert.Equal(1, comments.ItemCount);
            plan.Apply();

            string after = ReadSingleVmlDrawing(sheet);
            Assert.NotEqual(before, after);
            Assert.True(sheet.HasComment(1, 1));
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIgnoresVmlShapeWithInvalidCoordinates() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").SetComment("A1", "Malformed coordinate");
            XNamespace excelNamespace =
                "urn:schemas-microsoft-com:office:excel";
            using var document = EditSingleVmlDrawing(source, vml =>
                vml.Descendants(excelNamespace + "Row").Single().Value = "invalid");
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(3);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "comments");
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanRejectsVmlShapeWithoutObjectType() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").SetComment("A1", "Missing object type");
            XNamespace excelNamespace =
                "urn:schemas-microsoft-com:office:excel";
            using var document = EditSingleVmlDrawing(source, vml =>
                vml.Descendants(excelNamespace + "ClientData")
                    .Single()
                    .Attribute("ObjectType")
                    ?.Remove());
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.PlanInsertRows(3));

            Assert.Contains(
                "form controls",
                exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        private static string ReadSingleVmlDrawing(ExcelSheet sheet) {
            using var snapshot = SdkPackageSnapshot.Open(sheet.Document);
            using var reader = new StreamReader(Assert.Single(snapshot.Worksheet(sheet.Name).VmlDrawingParts).GetStream(FileMode.Open, FileAccess.Read));
            return reader.ReadToEnd();
        }

        private static ExcelDocument EditSingleVmlDrawing(ExcelDocument source, Action<XDocument> edit) =>
            SdkPackageSnapshot.EditAndLoad(source, package => {
                var vmlPart = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts);
                XDocument vml;
                using (Stream stream = vmlPart.GetStream(FileMode.Open, FileAccess.Read)) {
                    vml = XDocument.Load(stream);
                }
                edit(vml);
                using (Stream stream = vmlPart.GetStream(FileMode.Create)) {
                    vml.Save(stream, SaveOptions.DisableFormatting);
                }
            });
    }
}
