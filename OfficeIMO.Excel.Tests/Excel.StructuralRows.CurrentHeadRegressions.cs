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
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell("A2").SetValue("merged");
            sheet.Range("A2:B2").Merge();

            Worksheet worksheet = sheet.WorksheetPart.Worksheet!;
            MergeCells merges = worksheet.GetFirstChild<MergeCells>()!;
            var alternate = new AlternateContent(
                new AlternateContentChoice(new MergeCell { Reference = "C5:D5" }) { Requires = "unsupported" },
                new AlternateContentFallback());
            alternate.AddNamespaceDeclaration("unsupported", "urn:unsupported-merge-layout");
            merges.Append(alternate);

            sheet.DeleteRows(2);

            Assert.Null(worksheet.GetFirstChild<MergeCells>());
        }

        [Fact]
        public void Test_StructuralRows_PreservesOutOfGridNamesStructuredReferencesAndExternalTargets() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A3 Total");
            sheet.Cell(2, 1).SetValue(10);
            sheet.AddTable(
                "A1:A2",
                hasHeader: true,
                name: "Table1",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(1, 3).SetFormula("A1048577+SUM(Table1[A3 Total])");
            sheet.SetHyperlink(2, 1, "https://example.org/book.xlsx", display: "External");
            Hyperlink hyperlink = Assert.Single(sheet.WorksheetPart.Worksheet.Descendants<Hyperlink>());
            hyperlink.Location = $"Data!A{ExcelA1.MaxRows}";

            sheet.InsertRows(2);

            Assert.Equal("A1048577+SUM(Table1[A3 Total])", sheet.GetFormulaText(1, 3));
            Assert.Equal("A3", hyperlink.Reference!.Value);
            Assert.Equal($"Data!A{ExcelA1.MaxRows}", hyperlink.Location!.Value);
        }

        [Fact]
        public void Test_StructuralRows_RemapsOffice2010DataValidationTargetsAndFormulas() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(3, 1).SetValue(2);

            var validation = new X14.DataValidation(
                new X14.DataValidationForumla1(new Xm.Formula("A2>0")),
                new Xm.ReferenceSequence("B2:B3"));
            var validations = new X14.DataValidations(validation) { Count = 1U };
            sheet.WorksheetPart.Worksheet.Append(
                new ExtensionList(
                    new Extension(validations) {
                        Uri = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"
                    }));

            sheet.InsertRows(2);

            Assert.Equal("B3:B4", validation.ReferenceSequence!.Text);
            Assert.Equal("A3>0", validation.DataValidationForumla1!.Formula!.Text);
            Assert.Equal(1U, validations.Count!.Value);
        }

        [Fact]
        public void Test_StructuralRows_DoesNotRebaseRelativeReferencesToOtherSheets() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddSheet("Other");
            sheet.Cell(2, 1).SetValue(1);

            var validation = new DataValidation(
                new Formula1("Other!A2+SUM(Other!B2:B3)+SUM(Other!2:3)>0"),
                new Formula2("A2>0")) {
                SequenceOfReferences = new ListValue<StringValue> { InnerText = "B2" }
            };
            sheet.WorksheetPart.Worksheet.Append(
                new DataValidations(validation) { Count = 1U });

            sheet.InsertRows(2);

            Assert.Equal("B3", validation.SequenceOfReferences!.InnerText);
            Assert.Equal("Other!A2+SUM(Other!B2:B3)+SUM(Other!2:3)>0", validation.Formula1!.Text);
            Assert.Equal("A3>0", validation.Formula2!.Text);

            sheet.DeleteRows(2);

            Assert.Equal("B2", validation.SequenceOfReferences!.InnerText);
            Assert.Equal("Other!A2+SUM(Other!B2:B3)+SUM(Other!2:3)>0", validation.Formula1!.Text);
            Assert.Equal("A2>0", validation.Formula2!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RemapsStandardAndOffice2010IgnoredErrors() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(5, 1).SetValue("1");
            sheet.Cell(6, 1).SetValue("2");

            var standardError = new IgnoredError {
                SequenceOfReferences = new ListValue<StringValue> { InnerText = "A5:A6" },
                NumberStoredAsText = true
            };
            sheet.WorksheetPart.Worksheet.Append(new IgnoredErrors(standardError));

            var extendedError = new X14.IgnoredError(
                new Xm.ReferenceSequence("B5:B6")) {
                NumberStoredAsText = true
            };
            sheet.WorksheetPart.Worksheet.Append(
                new ExtensionList(
                    new Extension(new X14.IgnoredErrors(extendedError)) {
                        Uri = "{01252117-D84E-4E92-8308-4BE1C098FCBB}"
                    }));

            sheet.InsertRows(5);

            Assert.Equal("A6:A7", standardError.SequenceOfReferences!.InnerText);
            Assert.Equal("B6:B7", extendedError.ReferenceSequence!.Text);

            sheet.DeleteRows(5);

            Assert.Equal("A5:A6", standardError.SequenceOfReferences!.InnerText);
            Assert.Equal("B5:B6", extendedError.ReferenceSequence!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RemapsOffice2010ConditionalFormattingTargetsAndFormulas() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddSheet("Other");
            sheet.Cell(2, 1).SetValue(1);

            var rule = new X14.ConditionalFormattingRule(
                new Xm.Formula("A2>0"),
                new Xm.Formula("Other!A2>0")) {
                Type = ConditionalFormatValues.Expression,
                Priority = 1,
                Id = "{83B1F34C-CC5E-4C1E-BE8B-2E25B97CDE54}"
            };
            var formatting = new X14.ConditionalFormatting(
                rule,
                new Xm.ReferenceSequence("C2:C3"));
            var formattings = new X14.ConditionalFormattings(formatting);
            var knownExtension = new Extension(formattings) { Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}" };
            sheet.WorksheetPart.Worksheet.Append(new ExtensionList(knownExtension));
            ExcelRowMutationPlan baseline = sheet.PlanInsertRows(2);

            var inactiveFormula = new Xm.Formula("A2>0");
            var inactiveRange = new Xm.ReferenceSequence("C2:C3");
            var inactiveRule = new X14.ConditionalFormattingRule(inactiveFormula) {
                Type = ConditionalFormatValues.Expression,
                Priority = 2,
                Id = "{4C7EEC02-2795-4199-A021-B1301A2AB225}"
            };
            var choice = new AlternateContentChoice(new X14.ConditionalFormattings(
                new X14.ConditionalFormatting(inactiveRule, inactiveRange))) { Requires = "unknown" };
            choice.AddNamespaceDeclaration("unknown", "urn:example:unused-excel-rule");
            knownExtension.Append(new AlternateContent(choice));

            Assert.Equal(baseline.Impacts.Select(impact => (impact.Category, impact.ItemCount)),
                sheet.PlanInsertRows(2).Impacts.Select(impact => (impact.Category, impact.ItemCount)));
            sheet.InsertRows(2);

            Assert.Equal("C3:C4", formatting.GetFirstChild<Xm.ReferenceSequence>()!.Text);
            Xm.Formula[] formulas = rule.Elements<Xm.Formula>().ToArray();
            Assert.Equal("A3>0", formulas[0].Text);
            Assert.Equal("Other!A2>0", formulas[1].Text);
            Assert.Equal("C2:C3", inactiveRange.Text);
            Assert.Equal("A2>0", inactiveFormula.Text);

            sheet.DeleteRows(2);

            Assert.Equal("C2:C3", formatting.GetFirstChild<Xm.ReferenceSequence>()!.Text);
            Assert.Equal("A2>0", formulas[0].Text);
            Assert.Equal("Other!A2>0", formulas[1].Text);
        }

        [Fact]
        public void Test_StructuralRows_RejectsFormControlsBeforeMutation() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 1).SetValue("Keep");
            sheet.WorksheetPart.Worksheet.Append(new Controls());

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
            PivotTablePart pivotPart = Assert.Single(sheet.WorksheetPart.PivotTableParts);
            PivotTableCacheDefinitionPart cachePart = pivotPart.PivotTableCacheDefinitionPart!;
            WorksheetSource source = cachePart.PivotCacheDefinition!.CacheSource!.WorksheetSource!;
            source.Name = "PivotSourceData";
            source.Reference = null;
            source.Sheet = null;
            cachePart.PivotCacheDefinition.RefreshOnLoad = false;
            cachePart.PivotCacheDefinition.SaveData = true;
            sheet.InsertRows(3);
            Assert.True(cachePart.PivotCacheDefinition.RefreshOnLoad!.Value);
            Assert.False(cachePart.PivotCacheDefinition.SaveData!.Value);
            Assert.Equal(0U, cachePart.PivotTableCacheRecordsPart!.PivotCacheRecords!.Count!.Value);
            cachePart.PivotCacheDefinition.RefreshOnLoad = false;
            cachePart.PivotCacheDefinition.SaveData = true;
            cachePart.PivotTableCacheRecordsPart.PivotCacheRecords.Count = 1U;
            sheet.DeleteRows(4);
            Assert.True(cachePart.PivotCacheDefinition.RefreshOnLoad!.Value);
            Assert.False(cachePart.PivotCacheDefinition.SaveData!.Value);
            Assert.Equal(0U, cachePart.PivotTableCacheRecordsPart.PivotCacheRecords.Count!.Value);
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
