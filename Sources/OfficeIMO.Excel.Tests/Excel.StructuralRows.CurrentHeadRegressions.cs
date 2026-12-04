using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_StructuralRows_RemovesAnEmptyMergeListWithUnsupportedMarkup() {
            using var created = ExcelDocument.Create();
            ExcelSheet source = created.AddSheet("Data");
            source.Cell("A2").SetValue("merged");
            source.Range("A2:B2").Merge();
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet => {
                MergeCells merges = worksheet.GetFirstChild<MergeCells>()!;
                var alternate = new AlternateContent(
                    new AlternateContentChoice(new MergeCell { Reference = "C5:D5" }) { Requires = "unsupported" },
                    new AlternateContentFallback());
                alternate.AddNamespaceDeclaration("unsupported", "urn:unsupported-merge-layout");
                merges.Append(alternate);
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.DeleteRows(2);

            Assert.Null(sheet.SdkWorksheetPart().Worksheet.GetFirstChild<MergeCells>());
        }

        [Fact]
        public void Test_StructuralRows_PreservesOutOfGridNamesStructuredReferencesAndExternalTargets() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = created.AddSheet("Data");
            source.Cell(1, 1).SetValue("A3 Total");
            source.Cell(2, 1).SetValue(10);
            source.AddTable(
                "A1:A2",
                hasHeader: true,
                name: "Table1",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            source.Cell(1, 3).SetFormula("A1048577+SUM(Table1[A3 Total])");
            source.SetHyperlink(2, 1, "https://example.org/book.xlsx", display: "External");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data",
                worksheet => Assert.Single(worksheet.Descendants<Hyperlink>()).Location = $"Data!A{ExcelA1.MaxRows}");
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.InsertRows(2);

            Assert.Equal("A1048577+SUM(Table1[A3 Total])", sheet.GetFormulaText(1, 3));
            Hyperlink hyperlink = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<Hyperlink>());
            Assert.Equal("A3", hyperlink.Reference!.Value);
            Assert.Equal($"Data!A{ExcelA1.MaxRows}", hyperlink.Location!.Value);
        }

        [Fact]
        public void Test_StructuralRows_RemapsOffice2010DataValidationTargetsAndFormulas() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = created.AddSheet("Data");
            source.Cell(2, 1).SetValue(1);
            source.Cell(3, 1).SetValue(2);

            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet => {
                var authored = new X14.DataValidation(
                    new X14.DataValidationForumla1(new Xm.Formula("A2>0")),
                    new Xm.ReferenceSequence("B2:B3"));
                worksheet.Append(
                    new ExtensionList(
                        new Extension(new X14.DataValidations(authored) { Count = 1U }) {
                            Uri = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"
                        }));
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.InsertRows(2);

            X14.DataValidations validations = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<X14.DataValidations>());
            X14.DataValidation validation = Assert.Single(validations.Elements<X14.DataValidation>());
            Assert.Equal("B3:B4", validation.ReferenceSequence!.Text);
            Assert.Equal("A3>0", validation.DataValidationForumla1!.Formula!.Text);
            Assert.Equal(1U, validations.Count!.Value);
        }

        [Fact]
        public void Test_StructuralRows_DoesNotRebaseRelativeReferencesToOtherSheets() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(2, 1).SetValue(1);
            created.AddSheet("Other");

            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet =>
                worksheet.Append(
                    new DataValidations(new DataValidation(
                        new Formula1("Other!A2+SUM(Other!B2:B3)+SUM(Other!2:3)>0"),
                        new Formula2("A2>0")) {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "B2" }
                    }) { Count = 1U }));
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.InsertRows(2);

            DataValidation validation = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<DataValidation>());
            Assert.Equal("B3", validation.SequenceOfReferences!.InnerText);
            Assert.Equal("Other!A2+SUM(Other!B2:B3)+SUM(Other!2:3)>0", validation.Formula1!.Text);
            Assert.Equal("A3>0", validation.Formula2!.Text);

            sheet.DeleteRows(2);

            validation = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<DataValidation>());
            Assert.Equal("B2", validation.SequenceOfReferences!.InnerText);
            Assert.Equal("Other!A2+SUM(Other!B2:B3)+SUM(Other!2:3)>0", validation.Formula1!.Text);
            Assert.Equal("A2>0", validation.Formula2!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RemapsStandardAndOffice2010IgnoredErrors() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = created.AddSheet("Data");
            source.Cell(5, 1).SetValue("1");
            source.Cell(6, 1).SetValue("2");

            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet => {
                worksheet.Append(new IgnoredErrors(new IgnoredError {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A5:A6" },
                    NumberStoredAsText = true
                }));
                worksheet.Append(
                    new ExtensionList(
                        new Extension(new X14.IgnoredErrors(new X14.IgnoredError(
                            new Xm.ReferenceSequence("B5:B6")) {
                            NumberStoredAsText = true
                        })) {
                            Uri = "{01252117-D84E-4E92-8308-4BE1C098FCBB}"
                        }));
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.InsertRows(5);

            Worksheet saved = sheet.SdkWorksheetPart().Worksheet;
            Assert.Equal("A6:A7", Assert.Single(saved.Descendants<IgnoredError>()).SequenceOfReferences!.InnerText);
            Assert.Equal("B6:B7", Assert.Single(saved.Descendants<X14.IgnoredError>()).ReferenceSequence!.Text);

            sheet.DeleteRows(5);

            saved = sheet.SdkWorksheetPart().Worksheet;
            Assert.Equal("A5:A6", Assert.Single(saved.Descendants<IgnoredError>()).SequenceOfReferences!.InnerText);
            Assert.Equal("B5:B6", Assert.Single(saved.Descendants<X14.IgnoredError>()).ReferenceSequence!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RemapsOffice2010ConditionalFormattingTargetsAndFormulas() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(2, 1).SetValue(1);
            created.AddSheet("Other");
            const string ruleId = "{83B1F34C-CC5E-4C1E-BE8B-2E25B97CDE54}";
            const string inactiveRuleId = "{4C7EEC02-2795-4199-A021-B1301A2AB225}";

            using ExcelDocument known = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet => {
                var rule = new X14.ConditionalFormattingRule(
                    new Xm.Formula("A2>0"),
                    new Xm.Formula("Other!A2>0")) {
                    Type = ConditionalFormatValues.Expression,
                    Priority = 1,
                    Id = ruleId
                };
                var formatting = new X14.ConditionalFormatting(
                    rule,
                    new Xm.ReferenceSequence("C2:C3"));
                var formattings = new X14.ConditionalFormattings(formatting);
                worksheet.Append(new ExtensionList(new Extension(formattings) { Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}" }));
            });
            ExcelRowMutationPlan baseline = known.GetSheet("Data").PlanInsertRows(2);

            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(known, "Data", worksheet => {
                var inactiveRule = new X14.ConditionalFormattingRule(new Xm.Formula("A2>0")) {
                    Type = ConditionalFormatValues.Expression,
                    Priority = 2,
                    Id = inactiveRuleId
                };
                var choice = new AlternateContentChoice(new X14.ConditionalFormattings(
                    new X14.ConditionalFormatting(inactiveRule, new Xm.ReferenceSequence("C2:C3")))) { Requires = "unknown" };
                choice.AddNamespaceDeclaration("unknown", "urn:example:unused-excel-rule");
                worksheet.Descendants<WorksheetExtension>().Single(extension => extension.Uri == "{78C0D931-6437-407D-A8EE-F0AAD7539E65}")
                    .Append(new AlternateContent(choice));
            });
            ExcelSheet sheet = document.GetSheet("Data");

            Assert.Equal(baseline.Impacts.Select(impact => (impact.Category, impact.ItemCount)),
                sheet.PlanInsertRows(2).Impacts.Select(impact => (impact.Category, impact.ItemCount)));
            sheet.InsertRows(2);

            Worksheet saved = sheet.SdkWorksheetPart().Worksheet;
            X14.ConditionalFormattingRule savedRule = saved.Descendants<X14.ConditionalFormattingRule>().Single(rule => rule.Id == ruleId);
            X14.ConditionalFormattingRule savedInactiveRule = saved.Descendants<X14.ConditionalFormattingRule>().Single(rule => rule.Id == inactiveRuleId);
            Assert.Equal("C3:C4", savedRule.Parent!.GetFirstChild<Xm.ReferenceSequence>()!.Text);
            Xm.Formula[] formulas = savedRule.Elements<Xm.Formula>().ToArray();
            Assert.Equal("A3>0", formulas[0].Text);
            Assert.Equal("Other!A2>0", formulas[1].Text);
            Assert.Equal("C2:C3", savedInactiveRule.Parent!.GetFirstChild<Xm.ReferenceSequence>()!.Text);
            Assert.Equal("A2>0", savedInactiveRule.GetFirstChild<Xm.Formula>()!.Text);

            sheet.DeleteRows(2);

            savedRule = sheet.SdkWorksheetPart().Worksheet.Descendants<X14.ConditionalFormattingRule>().Single(rule => rule.Id == ruleId);
            formulas = savedRule.Elements<Xm.Formula>().ToArray();
            Assert.Equal("C2:C3", savedRule.Parent!.GetFirstChild<Xm.ReferenceSequence>()!.Text);
            Assert.Equal("A2>0", formulas[0].Text);
            Assert.Equal("Other!A2>0", formulas[1].Text);
        }

        [Fact]
        public void Test_StructuralRows_RejectsFormControlsBeforeMutation() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(2, 1).SetValue("Keep");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet => worksheet.Append(new Controls()));
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(2));

            Assert.Contains("form controls", exception.Message, System.StringComparison.OrdinalIgnoreCase);
            Assert.Equal("Keep", sheet.Cell(2, 1).GetValue<string>());
        }

        [Fact]
        public void Test_DeleteRows_ValidatesAllSharedFormulaGroupsBeforeMaterializingAny() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet first = document.AddSheet("First");
            ExcelSheet second = document.AddSheet("Second");
            first.Cell(2, 1).SetValue(1);
            first.Cell(3, 1).SetValue(2);
            second.Cell(2, 1).SetValue(1);
            second.Cell(3, 1).SetValue(2);

            AppendSharedFormulaGroup(first, sharedIndex: 31U, anchorReference: "B2:B3");
            AppendSharedFormulaGroup(second, sharedIndex: 32U, anchorReference: "B2:B2");

            Assert.Throws<InvalidOperationException>(() => first.DeleteRows(1));

            ExcelGridFormula[] firstFormulas = ExcelWorksheetScan.CellFormulas(first.GetOrCreateSheetData()).ToArray();
            Assert.Equal(2, firstFormulas.Length);
            Assert.All(firstFormulas, formula => Assert.Equal(ExcelFormulaKind.Shared, formula.FormulaType!.Value));
            Assert.Equal(31U, firstFormulas[0].SharedIndex!.Value);
            Assert.Equal(31U, firstFormulas[1].SharedIndex!.Value);
            Assert.Equal("A2*2", firstFormulas[0].Text);
            Assert.True(string.IsNullOrEmpty(firstFormulas[1].Text));
        }

        [Fact]
        public void Test_StructuralRows_InvalidatesNameBasedPivotSources()
        {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Region");
            sheet.Cell(1, 2).SetValue("Sales");
            sheet.Cell(2, 1).SetValue("East");
            sheet.Cell(2, 2).SetValue(10);
            sheet.Cell(3, 1).SetValue("West");
            sheet.Cell(3, 2).SetValue(20);
            sheet.AddTable("A1:B3", hasHeader: true, name: "PivotSourceData", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            sheet.AddPivotTable("A1:B3", "E10", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            using ExcelDocument named = SdkMarkupEdits.EditPivotAndLoad(document, "Data", pivotPart => {
                PivotTableCacheDefinitionPart cachePart = pivotPart.PivotTableCacheDefinitionPart!;
                WorksheetSource source = cachePart.PivotCacheDefinition!.CacheSource!.WorksheetSource!;
                source.Name = "PivotSourceData";
                source.Reference = null;
                source.Sheet = null;
                cachePart.PivotCacheDefinition.RefreshOnLoad = false;
                cachePart.PivotCacheDefinition.SaveData = true;
            });
            named.GetSheet("Data").InsertRows(3);
            using (var snapshot = SdkPackageSnapshot.Open(named)) {
                PivotTableCacheDefinitionPart cachePart = SdkMarkupEdits.PivotPart(snapshot, "Data").PivotTableCacheDefinitionPart!;
                Assert.True(cachePart.PivotCacheDefinition!.RefreshOnLoad!.Value);
                Assert.False(cachePart.PivotCacheDefinition.SaveData!.Value);
                Assert.Equal(0U, cachePart.PivotTableCacheRecordsPart!.PivotCacheRecords!.Count!.Value);
            }
            using ExcelDocument reset = SdkMarkupEdits.EditPivotAndLoad(named, "Data", pivotPart => {
                PivotTableCacheDefinitionPart cachePart = pivotPart.PivotTableCacheDefinitionPart!;
                cachePart.PivotCacheDefinition!.RefreshOnLoad = false;
                cachePart.PivotCacheDefinition.SaveData = true;
                cachePart.PivotTableCacheRecordsPart!.PivotCacheRecords!.Count = 1U;
            });
            reset.GetSheet("Data").DeleteRows(4);
            using (var snapshot = SdkPackageSnapshot.Open(reset)) {
                PivotTableCacheDefinitionPart cachePart = SdkMarkupEdits.PivotPart(snapshot, "Data").PivotTableCacheDefinitionPart!;
                Assert.True(cachePart.PivotCacheDefinition!.RefreshOnLoad!.Value);
                Assert.False(cachePart.PivotCacheDefinition.SaveData!.Value);
                Assert.Equal(0U, cachePart.PivotTableCacheRecordsPart!.PivotCacheRecords!.Count!.Value);
            }
        }

        private static void AppendSharedFormulaGroup(
            ExcelSheet sheet,
            uint sharedIndex,
            string anchorReference) {
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            ExcelGridRow firstRow = grid.Rows.Single(row => row.RowIndex == 2U);
            ExcelGridRow secondRow = grid.Rows.Single(row => row.RowIndex == 3U);
            firstRow.Append(new ExcelGridCell {
                Reference = "B2",
                CellFormula = new ExcelGridFormula("A2*2") {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = sharedIndex,
                    Reference = anchorReference
                }
            });
            secondRow.Append(new ExcelGridCell {
                Reference = "B3",
                CellFormula = new ExcelGridFormula {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = sharedIndex
                }
            });
        }
    }
}
