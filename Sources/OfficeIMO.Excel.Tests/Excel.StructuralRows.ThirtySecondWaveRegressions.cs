using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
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
            ExcelGridFormula formula = Assert.Single(ExcelWorksheetScan.CellFormulas(sheet.GetWorksheetGridIncludingPendingCells()));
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
            ExcelWorksheetGrid grid = summary.GetOrCreateSheetData();
            for (int column = 1; column < 128; column++) {
                summary.Cell(1, column).SetValue(column);
            }
            ExcelGridRow row = Assert.Single(grid.Rows);
            row.Append(new ExcelGridCell {
                Reference = "DX1",
                CellFormula = new ExcelGridFormula("1+1")
            });
            summary.Cell(1, 128).SetValue(128);
            Assert.True(document.HasPendingDirectCellValues);
            Assert.Single(ExcelWorksheetScan.CellFormulas(grid));
            ExcelSheet data = AddWorksheetWithoutMaterializingPending(document, "Data");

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
        public void Test_StructuralRows_MutationPlanCountsFormulasRemovedWithMetadata() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(
                    new DataValidations(new DataValidation(new Formula1("B1")) {
                        SequenceOfReferences = new ListValue<StringValue> {
                            InnerText = "A5"
                        }
                    }) { Count = 1U },
                    new ConditionalFormatting(
                        new ConditionalFormattingRule(new Formula("C1")) {
                            Type = ConditionalFormatValues.Expression,
                            Priority = 1
                        }) {
                        SequenceOfReferences = new ListValue<StringValue> {
                            InnerText = "A5"
                        }
                    }));
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanDeleteRows(5);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(2, formulas.ItemCount);
            plan.Apply();
            using var snapshot = SdkPackageSnapshot.Open(document);
            Assert.Empty(
                snapshot.Worksheet("Data").Worksheet.Descendants<DataValidation>());
            Assert.Empty(
                snapshot.Worksheet("Data").Worksheet.Descendants<ConditionalFormatting>());
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanClassifiesSparklineGroupDateAxisFormula() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalData = original.AddSheet("Data");
            ExcelSheet originalSummary = original.AddSheet("Summary");
            originalData.Cell(5, 1).SetValue(1);
            originalData.Cell(6, 1).SetValue(2);
            originalSummary.Cell(1, 1).SetValue(1);
            originalSummary.Cell(2, 1).SetValue(2);
            originalSummary.AddSparklines("'Data'!A5:A6", "B1");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                X14.SparklineGroup group = Assert.Single(
                    GetWorksheetPartByName(package, "Summary").Worksheet.Descendants<X14.SparklineGroup>());
                X14.Sparkline sparkline = Assert.Single(group.Descendants<X14.Sparkline>());
                sparkline.Formula!.Text = "'Summary'!A1:A2";
                group.Formula = new Xm.Formula("'Data'!A5:A6");
            });
            ExcelSheet data = document["Data"];

            ExcelRowMutationPlan plan = data.PlanInsertRows(5);

            ExcelMutationImpact sparklines = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "sparklines");
            Assert.Equal(1, sparklines.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanClassifiesTargetSheetSparklineGroupDateAxisFormula() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(1, 1).SetValue(1);
            originalSheet.Cell(2, 1).SetValue(2);
            originalSheet.Cell(5, 1).SetValue(5);
            originalSheet.Cell(6, 1).SetValue(6);
            originalSheet.AddSparklines("A1:A2", "B1");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                Assert.Single(GetWorksheetPartByName(package, "Data").Worksheet.Descendants<X14.SparklineGroup>())
                    .Formula = new Xm.Formula("A5:A6"));
            ExcelSheet sheet = document["Data"];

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
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(new MergeCells(new MergeCell { Reference = "A1:B1" })));
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "merged-cells");
            plan.Apply();
            using var snapshot = SdkPackageSnapshot.Open(document);
            MergeCells merges = Assert.Single(snapshot.Worksheet("Data").Worksheet.Elements<MergeCells>());
            Assert.Null(merges.Count);
            Assert.Equal(
                "A1:B1",
                Assert.Single(merges.Elements<MergeCell>()).Reference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_UnchangedRowBreakContainerIsNotNormalized() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(new RowBreaks(new Break {
                    Id = 1U,
                    ManualPageBreak = true
                })));
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "worksheet-range-metadata");
            plan.Apply();
            // Read the engine's worksheet markup: a saved copy would run the save-time preflight first.
            const int spreadsheet = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML;
            OfficeIMO.OpenXml.Internal.OfficeXmlNode rowBreaks = Assert.Single(
                sheet.WorksheetMetadataRoot.Children(spreadsheet, "rowBreaks").ToList());
            Assert.Null(rowBreaks.Attribute("count"));
            Assert.Null(rowBreaks.Attribute("manualBreakCount"));
            Assert.Equal("1", Assert.Single(rowBreaks.Children(spreadsheet, "brk").ToList()).Attribute("id"));
        }

        [Fact]
        public void Test_StructuralRows_UnchangedValidationContainersAreNotNormalized() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(
                    new DataValidations(
                        new DataValidation {
                            SequenceOfReferences = new ListValue<StringValue> {
                                InnerText = "A1"
                            }
                        }),
                    new ExtensionList(
                        new Extension(new X14.DataValidations(
                            new X14.DataValidation(new Xm.ReferenceSequence("B1")))) {
                            Uri = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"
                        })));
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "validation");
            plan.Apply();
            // Read the engine's worksheet markup: a saved copy would run the save-time preflight first.
            const int spreadsheet = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML;
            OfficeIMO.OpenXml.Internal.OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            Assert.Null(Assert.Single(worksheet.Children(spreadsheet, "dataValidations").ToList()).Attribute("count"));
            OfficeIMO.OpenXml.Internal.OfficeXmlNode extended = Assert.Single(
                worksheet.Child(spreadsheet, "extLst").Children(spreadsheet, "ext").ToList()
                    .SelectMany(extension => extension.Children().ToList())
                    .Where(child => child.LocalName == "dataValidations"
                        && child.NamespaceUri == "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"));
            Assert.Null(extended.Attribute("count"));
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanChargesNamedPivotLookup() {
            using var original = ExcelDocument.Create(new MemoryStream());
            CreatePivotSheet(original);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                WorksheetSource source = Assert.Single(
                    GetWorksheetPartByName(package, "Data").PivotTableParts).PivotTableCacheDefinitionPart!
                    .PivotCacheDefinition!.CacheSource!.WorksheetSource!;
                source.Reference = null;
                source.Sheet = null;
                source.Name = "MissingPivotSource";
                CommitPivotFixture((PivotCacheDefinition)source.Ancestors<PivotCacheDefinition>().Single());
                package.WorkbookPart!.Workbook.DefinedNames = new DefinedNames(
                    new DefinedName("'Data'!$A$1:$A$2") { Name = "OtherName" });
            });

            ExcelRowMutationPlan namedPlan = document["Data"].PlanInsertRows(5);
            using var unnamed = SdkPackageSnapshot.EditAndLoad(document, package => {
                var cache = Assert.Single(GetWorksheetPartByName(package, "Data").PivotTableParts).PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
                cache.CacheSource!.WorksheetSource!.Name = null;
                CommitPivotFixture(cache);
            });
            ExcelRowMutationPlan unnamedPlan = unnamed["Data"].PlanInsertRows(5);

            Assert.True(namedPlan.ScannedElements > unnamedPlan.ScannedElements);
        }

        // The exact budget below is the impact scan's own count. Load the package's XML parts first, as an
        // open workbook that has read them would, so the separate size check for unread parts does not
        // charge the theme and other parts the impact scan never inspects.
        private static void LoadPackageXmlRoots(ExcelSheet sheet) {
            var visited = new HashSet<OfficeIMO.Excel.OpenXml.ExcelPartRef>();
            var pending = new Stack<OfficeIMO.Excel.OpenXml.ExcelPartRef>(sheet.ReadSheetPackageRootParts());
            while (pending.Count > 0) {
                OfficeIMO.Excel.OpenXml.ExcelPartRef part = pending.Pop();
                if (!visited.Add(part)) continue;
                if (part.ContentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase)) _ = part.Root;
                foreach ((_, OfficeIMO.Excel.OpenXml.ExcelPartRef target) in part.Parts) pending.Push(target);
            }
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanUsesChargedWorksheetSortSnapshot() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                var sortState = new SortState { Reference = "A1:A64" };
                for (int index = 1; index <= 64; index++) {
                    sortState.Append(new SortCondition {
                        Reference = $"A{index}:A{index}"
                    });
                }
                GetWorksheetPartByName(package, "Data").Worksheet.Append(
                    new AutoFilter(sortState) { Reference = "A1:A64" });
            });
            ExcelSheet sheet = document["Data"];
            LoadPackageXmlRoots(sheet);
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
            var row = sheet.GetOrCreateSheetData().AppendRow();
            row.RowIndex = 1U;
            for (int column = 1; column <= 64; column++) {
                row.Append(new ExcelGridCell {
                    Reference = ExcelA1.CellReference(1, column),
                    ValueText = column.ToString(System.Globalization.CultureInfo.InvariantCulture)
                });
            }
            LoadPackageXmlRoots(sheet);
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
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            const string spreadsheetNamespace =
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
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
                GetWorksheetPartByName(package, "Data").Worksheet.Append(tags);
            });
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "worksheet-range-metadata");
            plan.Apply();
            using var snapshot = SdkPackageSnapshot.Open(document);
            Worksheet worksheet = snapshot.Worksheet("Data").Worksheet;
            OpenXmlElement tags = Assert.Single(worksheet.Descendants(),
                element => element.LocalName == "cellSmartTags" && element.NamespaceUri == spreadsheetNamespace);
            OpenXmlElement tag = Assert.Single(worksheet.Descendants(),
                element => element.LocalName == "cellSmartTag" && element.NamespaceUri == spreadsheetNamespace);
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
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(
                    new Scenarios(new Scenario(
                        new InputCells { CellReference = "A1", Val = "10" }) {
                        Name = "Stable"
                    }) {
                        SequenceOfReferences = new ListValue<StringValue> {
                            InnerText = "A1"
                        }
                    }));
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(
                plan.Impacts,
                impact => impact.Category == "worksheet-range-metadata");
            plan.Apply();
            using var snapshot = SdkPackageSnapshot.Open(document);
            Scenario scenario = Assert.Single(snapshot.Worksheet("Data").Worksheet.Descendants<Scenario>());
            Assert.Null(scenario.Count);
            Assert.Equal(
                "A1",
                Assert.Single(scenario.Elements<InputCells>())
                    .CellReference!.Value);
        }
    }
}
