using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MutationPlanIgnoresUnchangedValidationAndFormattingRules() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(
                    new DataValidations(new DataValidation {
                        SequenceOfReferences = new ListValue<StringValue> {
                            InnerText = "A1:A2"
                        }
                    }) { Count = 1U },
                    new ConditionalFormatting(
                        new ConditionalFormattingRule {
                            Type = ConditionalFormatValues.DuplicateValues,
                            Priority = 1
                        }) {
                        SequenceOfReferences = new ListValue<StringValue> {
                            InnerText = "B1:B2"
                        }
                    }));
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(100);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "validation");
            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "conditional-formatting");
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIgnoresUnchangedMergesSparklinesAndComments() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(1, 1).SetValue(1);
            originalSheet.Cell(1, 2).SetValue(2);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(
                    new MergeCells(new MergeCell { Reference = "A1:B2" }) {
                        Count = 1U
                    }));
            ExcelSheet sheet = document["Data"];
            sheet.AddSparklines("A1:B1", "C1");
            sheet.SetComment("D1", "Legacy");
            sheet.AddThreadedComment("E1", "Threaded");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(100);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "merged-cells");
            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "sparklines");
            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "comments");
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesUnchangedSharedFormulaMaterialization() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet other = document.AddSheet("Other");
            other.Cell(2, 1).SetValue(1);
            other.Cell(3, 1).SetValue(2);
            AppendSharedFormulaGroup(
                other,
                sharedIndex: 71U,
                anchorReference: "B2:B3");
            ExcelGridCell anchor = other.TryGetExistingCell(2, 2)!;
            anchor.CellFormula!.Text = "1+1";

            ExcelRowMutationPlan plan = data.PlanInsertRows(100);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(2, formulas.ItemCount);
        }
    }
}
