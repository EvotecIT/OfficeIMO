using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RejectsPartialDeletionOfDataTableOwner() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 3).SetValue(10);
            sheet.Cell(3, 3).SetValue(20);
            sheet.Cell(4, 3).SetValue(30);

            ExcelGridCell owner = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "C2");
            owner.CellFormula = new ExcelGridFormula {
                FormulaType = ExcelFormulaKind.DataTable,
                Reference = "C2:C4",
                R1 = "A1"
            };

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(2));

            Assert.Contains("data-table", exception.Message);
            Assert.Equal("C2:C4", owner.CellFormula.Reference!);
            Assert.Equal(20, sheet.Cell(3, 3).GetValue<int>());
        }

        [Fact]
        public void Test_StructuralRows_RewritesCrossSheetOffice2010ConditionalFormattingFormulas() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(3, 1).SetValue(1);
            original.AddSheet("Summary");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                var rule = new X14.ConditionalFormattingRule(new Xm.Formula("Data!A3>0")) {
                    Type = ConditionalFormatValues.Expression,
                    Priority = 1,
                    Id = "{9BBD0D84-319F-4BF5-8812-B855645AC843}"
                };
                GetWorksheetPartByName(package, "Summary").Worksheet.Append(
                    new ExtensionList(
                        new Extension(new X14.ConditionalFormattings(new X14.ConditionalFormatting(
                            rule,
                            new Xm.ReferenceSequence("C2")))) {
                            Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                        }));
            });

            document["Data"].InsertRows(3);

            using var snapshot = SdkPackageSnapshot.Open(document);
            X14.ConditionalFormatting formatting = Assert.Single(
                snapshot.Worksheet("Summary").Worksheet.Descendants<X14.ConditionalFormatting>());
            Assert.Equal("Data!A4>0", Assert.Single(formatting.Descendants<Xm.Formula>()).Text);
            Assert.Equal("C2", formatting.GetFirstChild<Xm.ReferenceSequence>()!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RebasesCalculatedTableFormulaWithItsDataAnchor() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(1, 1).SetValue("Value");
            originalSheet.Cell(1, 2).SetValue("Result");
            originalSheet.Cell(2, 1).SetValue(10);
            originalSheet.Cell(3, 1).SetValue(20);
            originalSheet.AddTable(
                "A1:B3",
                hasHeader: true,
                name: "CalculatedData",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                Table edited = Assert.Single(GetWorksheetPartByName(package, "Data").TableDefinitionParts).Table;
                edited.Descendants<TableColumn>()
                    .Single(column => column.Name?.Value == "Result")
                    .Append(new CalculatedColumnFormula("A2*2"));
                edited.Save();
            });
            ExcelSheet sheet = document["Data"];

            sheet.DeleteRows(2);

            using var snapshot = SdkPackageSnapshot.Open(document);
            Table table = Assert.Single(snapshot.Worksheet("Data").TableDefinitionParts).Table;
            Assert.Equal("A2*2", Assert.Single(table.Descendants<CalculatedColumnFormula>()).Text);
            Assert.Equal("A1:B2", table.Reference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_NormalizesImplicitRowIndicesForShiftAndOverflow() {
            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Move");
                ExcelGridRow row = Assert.Single(sheet.GetWorksheetGridIncludingPendingCells().Rows);
                ExcelGridCell cell = Assert.Single(row.Cells());
                row.RowIndex = null;

                sheet.InsertRows(1);

                Assert.Equal(2U, row.RowIndex!.Value);
                Assert.Equal("A2", cell.Reference);
                Assert.Equal("Move", sheet.Cell(2, 1).GetValue<string>());
            }

            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(ExcelA1.MaxRows, 1).SetValue("Boundary");
                ExcelGridRow row = Assert.Single(sheet.GetWorksheetGridIncludingPendingCells().Rows);
                ExcelGridCell cell = Assert.Single(row.Cells());
                row.RowIndex = null;

                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));

                Assert.Null(row.RowIndex);
                Assert.Equal($"A{ExcelA1.MaxRows}", cell.Reference);
            }
        }

        [Fact]
        public void Test_StructuralRows_RejectsR1C1ReferenceModeBeforeMutation() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(3, 1).SetValue("Keep");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                Workbook workbook = package.WorkbookPart!.Workbook;
                workbook.RemoveAllChildren<CalculationProperties>();
                workbook.Append(new CalculationProperties {
                    ReferenceMode = ReferenceModeValues.R1C1
                });
            });
            ExcelSheet sheet = document["Data"];

            InvalidOperationException insert = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(3));
            InvalidOperationException delete = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(3));

            Assert.Contains("R1C1", insert.Message);
            Assert.Contains("R1C1", delete.Message);
            Assert.Equal("Keep", sheet.Cell(3, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RemapsScenarioResultAndInputReferences() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(5, 1).SetValue(1);
            originalSheet.Cell(6, 1).SetValue(2);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(new Scenarios(
                    new Scenario(new InputCells { CellReference = "A5", Val = "10" }) { Name = "Best", Count = 1U }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A5:A6" }
                }));
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(5);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Scenarios scenarios = Assert.Single(snapshot.Worksheet("Data").Worksheet.Elements<Scenarios>());
                Assert.Equal("A6:A7", scenarios.SequenceOfReferences!.InnerText);
                Assert.Equal("A6", Assert.Single(scenarios.Descendants<InputCells>()).CellReference!.Value);
            }

            sheet.DeleteRows(5);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Scenarios scenarios = Assert.Single(snapshot.Worksheet("Data").Worksheet.Elements<Scenarios>());
                Assert.Equal("A5:A6", scenarios.SequenceOfReferences!.InnerText);
                Assert.Equal("A5", Assert.Single(scenarios.Descendants<InputCells>()).CellReference!.Value);
                Assert.Equal(1U, Assert.Single(scenarios.Elements<Scenario>()).Count!.Value);
            }
        }

        [Fact]
        public void Test_StructuralRows_RemapsCustomSheetViewAutoFilters() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(5, 1).SetValue("Header");
            originalSheet.Cell(6, 1).SetValue("Value");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(new CustomSheetViews(
                    new CustomSheetView(new AutoFilter { Reference = "A5:B6" }) {
                        Guid = "{2FC474E2-3AF8-43D5-93AC-5AF7D9A41923}"
                    })));
            ExcelSheet sheet = document["Data"];
            string CustomViewFilter() {
                using var snapshot = SdkPackageSnapshot.Open(document);
                return Assert.Single(snapshot.Worksheet("Data").Worksheet.Descendants<CustomSheetView>())
                    .GetFirstChild<AutoFilter>()!.Reference!.Value!;
            }

            sheet.InsertRows(5);

            Assert.Equal("A6:B7", CustomViewFilter());

            sheet.DeleteRows(5);

            Assert.Equal("A5:B6", CustomViewFilter());
        }
    }
}
