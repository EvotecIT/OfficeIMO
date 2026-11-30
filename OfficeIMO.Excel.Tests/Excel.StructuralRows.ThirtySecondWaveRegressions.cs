using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MutationPlanCountsFormulaRemovedWithDeletedRow() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(5, 1).SetFormula("1+1");
            CellFormula formula = Assert.Single(
                sheet.WorksheetPart.Worksheet.Descendants<CellFormula>());
            formula.CalculateCell = true;

            ExcelRowMutationPlan plan = sheet.PlanDeleteRows(5);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(1, formulas.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanCountsFormulaReplacedByPendingOrdinaryValue() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet summary = document.AddSheet("Summary");
            SheetData sheetData = summary.WorksheetPart.Worksheet.GetFirstChild<SheetData>()!;
            for (int column = 1; column < 128; column++) {
                summary.Cell(1, column).SetValue(column);
            }
            Row row = Assert.Single(sheetData.Elements<Row>());
            row.Append(new Cell {
                CellReference = "DX1",
                CellFormula = new CellFormula("1+1")
            });
            summary.Cell(1, 128).SetValue(128);
            Assert.True(document.HasPendingDirectCellValues);
            Assert.Single(summary.WorksheetPart.Worksheet.Descendants<CellFormula>());
            ExcelSheet data = AddWorksheetWithoutMaterializingPending(document, "Data");

            ExcelRowMutationPlan plan = data.PlanInsertRows(100);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(1, formulas.ItemCount);
            plan.Apply();
            CellFormula formula = Assert.Single(
                summary.WorksheetPart.Worksheet.Descendants<CellFormula>());
            Assert.True(formula.CalculateCell?.Value);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanCountsFormulasRemovedWithMetadata() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            var validation = new DataValidation(new Formula1("B1")) {
                SequenceOfReferences = new ListValue<StringValue> {
                    InnerText = "A5"
                }
            };
            var formatting = new ConditionalFormatting(
                new ConditionalFormattingRule(new Formula("C1")) {
                    Type = ConditionalFormatValues.Expression,
                    Priority = 1
                }) {
                SequenceOfReferences = new ListValue<StringValue> {
                    InnerText = "A5"
                }
            };
            sheet.WorksheetPart.Worksheet.Append(
                new DataValidations(validation) { Count = 1U },
                formatting);

            ExcelRowMutationPlan plan = sheet.PlanDeleteRows(5);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(2, formulas.ItemCount);
            plan.Apply();
            Assert.Empty(
                sheet.WorksheetPart.Worksheet.Descendants<DataValidation>());
            Assert.Empty(
                sheet.WorksheetPart.Worksheet.Descendants<ConditionalFormatting>());
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanClassifiesSparklineGroupDateAxisFormula() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet summary = document.AddSheet("Summary");
            data.Cell(5, 1).SetValue(1);
            data.Cell(6, 1).SetValue(2);
            summary.Cell(1, 1).SetValue(1);
            summary.Cell(2, 1).SetValue(2);
            summary.AddSparklines("'Data'!A5:A6", "B1");
            X14.SparklineGroup group = Assert.Single(
                summary.WorksheetPart.Worksheet.Descendants<X14.SparklineGroup>());
            X14.Sparkline sparkline = Assert.Single(group.Descendants<X14.Sparkline>());
            sparkline.Formula!.Text = "'Summary'!A1:A2";
            group.Formula = new Xm.Formula("'Data'!A5:A6");

            ExcelRowMutationPlan plan = data.PlanInsertRows(5);

            ExcelMutationImpact sparklines = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "sparklines");
            Assert.Equal(1, sparklines.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanClassifiesTargetSheetSparklineGroupDateAxisFormula() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue(1);
            sheet.Cell(2, 1).SetValue(2);
            sheet.Cell(5, 1).SetValue(5);
            sheet.Cell(6, 1).SetValue(6);
            sheet.AddSparklines("A1:A2", "B1");
            X14.SparklineGroup group = Assert.Single(
                sheet.WorksheetPart.Worksheet.Descendants<X14.SparklineGroup>());
            group.Formula = new Xm.Formula("A5:A6");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            ExcelMutationImpact sparklines = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "sparklines");
            Assert.Equal(1, sparklines.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanRejectsRemovedWorksheet() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet original = document.AddSheet("Data");
            ExcelRowMutationPlan plan = original.PlanInsertRows(1);
            document.RemoveWorksheet("Data");
            ExcelSheet replacement = document.AddSheet("Data");
            replacement.Cell(1, 1).SetValue("Replacement");

            InvalidOperationException exception =
                Assert.Throws<InvalidOperationException>(() => plan.Apply());

            Assert.Contains("no longer part", exception.Message);
            Assert.Equal("Replacement", replacement.Cell(1, 1).GetValue<string>());
            Assert.True(plan.IsConsumed);
            Assert.False(plan.IsApplied);
        }

        [Fact]
        public void Test_StructuralRows_UnchangedMergeContainerIsNotNormalized() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            var merges = new MergeCells(new MergeCell { Reference = "A1:B1" });
            sheet.WorksheetPart.Worksheet.Append(merges);

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "merged-cells");
            plan.Apply();
            Assert.Null(merges.Count);
            Assert.Equal(
                "A1:B1",
                Assert.Single(merges.Elements<MergeCell>()).Reference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_UnchangedRowBreakContainerIsNotNormalized() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            var pageBreak = new Break {
                Id = 1U,
                ManualPageBreak = true
            };
            var rowBreaks = new RowBreaks(pageBreak);
            sheet.WorksheetPart.Worksheet.Append(rowBreaks);

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "worksheet-range-metadata");
            plan.Apply();
            Assert.Null(rowBreaks.Count);
            Assert.Null(rowBreaks.ManualBreakCount);
            Assert.Equal(1U, pageBreak.Id!.Value);
        }

        [Fact]
        public void Test_StructuralRows_UnchangedValidationContainersAreNotNormalized() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            var standard = new DataValidations(
                new DataValidation {
                    SequenceOfReferences = new ListValue<StringValue> {
                        InnerText = "A1"
                    }
                });
            var extended = new X14.DataValidations(
                new X14.DataValidation(new Xm.ReferenceSequence("B1")));
            sheet.WorksheetPart.Worksheet.Append(
                standard,
                new ExtensionList(
                    new Extension(extended) {
                        Uri = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"
                    }));

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "validation");
            plan.Apply();
            Assert.Null(standard.Count);
            Assert.Null(extended.Count);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanChargesNamedPivotLookup() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = CreatePivotSheet(document);
            WorksheetSource source = Assert.Single(
                sheet.WorksheetPart.PivotTableParts).PivotTableCacheDefinitionPart!
                .PivotCacheDefinition!.CacheSource!.WorksheetSource!;
            source.Reference = null;
            source.Sheet = null;
            source.Name = "MissingPivotSource";
            CommitPivotFixture((PivotCacheDefinition)source.Ancestors<PivotCacheDefinition>().Single());
            document.WorkbookRoot.DefinedNames = new DefinedNames(
                new DefinedName("'Data'!$A$1:$A$2") { Name = "OtherName" });

            ExcelRowMutationPlan namedPlan = sheet.PlanInsertRows(5);
            var cache = Assert.Single(sheet.WorksheetPart.PivotTableParts).PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
            cache.CacheSource!.WorksheetSource!.Name = null;
            CommitPivotFixture(cache);
            ExcelRowMutationPlan unnamedPlan = sheet.PlanInsertRows(5);

            Assert.True(namedPlan.ScannedElements > unnamedPlan.ScannedElements);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanUsesChargedWorksheetSortSnapshot() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            var sortState = new SortState { Reference = "A1:A64" };
            for (int index = 1; index <= 64; index++) {
                sortState.Append(new SortCondition {
                    Reference = $"A{index}:A{index}"
                });
            }
            sheet.WorksheetPart.Worksheet.Append(
                new AutoFilter(sortState) { Reference = "A1:A64" });
            _ = document.OpenXmlDocument.WorkbookPart?.ThemePart?.Theme;
            ExcelRowMutationPlan baseline = sheet.PlanInsertRows(65);

            ExcelRowMutationPlan exactBudget = sheet.PlanInsertRows(
                65,
                options: new ExcelMutationPlanOptions {
                    MaximumScannedElements = baseline.ScannedElements
                });

            Assert.Equal(baseline.ScannedElements, exactBudget.ScannedElements);
            Assert.DoesNotContain(
                exactBudget.Impacts,
                impact => impact.Category == "worksheet-range-metadata");
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanUsesChargedWorksheetCellSnapshot() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            SheetData sheetData =
                sheet.WorksheetPart.Worksheet.GetFirstChild<SheetData>()!;
            var row = new Row { RowIndex = 1U };
            for (int column = 1; column <= 64; column++) {
                row.Append(new Cell {
                    CellReference = ExcelA1.CellReference(1, column),
                    CellValue = new CellValue(column)
                });
            }
            sheetData.Append(row);
            _ = document.OpenXmlDocument.WorkbookPart?.ThemePart?.Theme;
            ExcelRowMutationPlan baseline = sheet.PlanInsertRows(2);

            ExcelRowMutationPlan exactBudget = sheet.PlanInsertRows(
                2,
                options: new ExcelMutationPlanOptions {
                    MaximumScannedElements = baseline.ScannedElements
                });

            Assert.Equal(baseline.ScannedElements, exactBudget.ScannedElements);
            Assert.DoesNotContain(
                exactBudget.Impacts,
                impact => impact.Category == "worksheet-cells");
        }

        [Fact]
        public void Test_StructuralRows_UnchangedCellSmartTagCountIsNotNormalized() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            const string spreadsheetNamespace =
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var tags = new OpenXmlUnknownElement(
                string.Empty,
                "cellSmartTags",
                spreadsheetNamespace);
            tags.SetAttribute(new OpenXmlAttribute(
                string.Empty,
                "count",
                string.Empty,
                "9"));
            var tag = new OpenXmlUnknownElement(
                string.Empty,
                "cellSmartTag",
                spreadsheetNamespace);
            tag.SetAttribute(new OpenXmlAttribute(
                string.Empty,
                "r",
                string.Empty,
                "A1"));
            tags.Append(tag);
            sheet.WorksheetPart.Worksheet.Append(tags);

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "worksheet-range-metadata");
            plan.Apply();
            Assert.Equal(
                "9",
                tags.GetAttributes()
                    .Single(attribute => attribute.LocalName == "count")
                    .Value);
            Assert.Equal(
                "A1",
                tag.GetAttributes()
                    .Single(attribute => attribute.LocalName == "r")
                    .Value);
        }

        [Fact]
        public void Test_StructuralRows_UnchangedScenarioCountIsNotNormalized() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            var scenario = new Scenario(
                new InputCells { CellReference = "A1", Val = "10" }) {
                Name = "Stable"
            };
            sheet.WorksheetPart.Worksheet.Append(
                new Scenarios(scenario) {
                    SequenceOfReferences = new ListValue<StringValue> {
                        InnerText = "A1"
                    }
                });

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "worksheet-range-metadata");
            plan.Apply();
            Assert.Null(scenario.Count);
            Assert.Equal(
                "A1",
                Assert.Single(scenario.Elements<InputCells>())
                    .CellReference!.Value);
        }
    }
}
