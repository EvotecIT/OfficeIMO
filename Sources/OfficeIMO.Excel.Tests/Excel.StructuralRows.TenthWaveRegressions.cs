using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_TracksTableFormulaTargetsIndependentlyFromTableMovement() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(5, 1).SetValue("Value");
            sourceSheet.Cell(5, 2).SetValue("Result");
            sourceSheet.Cell(6, 1).SetValue(10);
            sourceSheet.Cell(7, 1).SetValue(20);
            sourceSheet.AddTable(
                "A5:B7",
                hasHeader: true,
                name: "CalculatedData",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Table table = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts).Table!;
                TableColumn resultColumn = table.Descendants<TableColumn>()
                    .Single(column => column.Name?.Value == "Result");
                resultColumn.Append(new CalculatedColumnFormula("A1+A5"));
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.InsertRows(3);

            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            Table movedTable = Assert.Single(snapshot.Worksheet("Data").TableDefinitionParts).Table!;
            Assert.Equal("A6:B8", movedTable.Reference!.Value);
            Assert.Equal("A1+A6", Assert.Single(movedTable.Descendants<CalculatedColumnFormula>()).Text);
        }

        [Fact]
        public void Test_StructuralRows_ShrinksPartiallyDeletedRelativeAnchoredRanges() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(1, 2).SetValue(1);
            sourceSheet.Cell(2, 1).SetValue(2);
            sourceSheet.Cell(3, 1).SetValue(3);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                var validation = new DataValidation(
                    new Formula1("SUM(A2:A3)>0"),
                    new Formula2("SUM($A2:A$3)>0")) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "B1" }
                };
                package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(
                    new DataValidations(validation) { Count = 1U });
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.DeleteRows(2);

            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            DataValidation validation = Assert.Single(snapshot.Worksheet("Data").Worksheet!.Descendants<DataValidation>());
            Assert.Equal("SUM(A2:A2)>0", validation.Formula1!.Text);
            Assert.Equal("SUM($A2:A$2)>0", validation.Formula2!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RenumbersScenarioViewIndicesAfterRemoval() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(2, 1).SetValue(1);
            sourceSheet.Cell(3, 1).SetValue(2);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                var removed = new Scenario(
                    new InputCells { CellReference = "A2", Val = "1" }) {
                    Name = "Removed",
                    Count = 1U
                };
                var surviving = new Scenario(
                    new InputCells { CellReference = "A3", Val = "2" }) {
                    Name = "Surviving",
                    Count = 1U
                };
                package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(new Scenarios(removed, surviving) {
                    Current = 1U,
                    Show = 1U
                });
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.DeleteRows(2);

            using (SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document)) {
                Scenarios scenarios = snapshot.Worksheet("Data").Worksheet!.GetFirstChild<Scenarios>()!;
                Scenario surviving = Assert.Single(scenarios.Elements<Scenario>());
                Assert.Equal("Surviving", surviving.Name!.Value);
                Assert.Equal(0U, scenarios.Current!.Value);
                Assert.Equal(0U, scenarios.Show!.Value);
                Assert.Equal("A2", Assert.Single(surviving.Elements<InputCells>()).CellReference!.Value);
            }
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_RejectsVmlOnlyFormControlsAtomically() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(2, 1).SetValue("Keep");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                WorksheetPart worksheetPart = package.WorkbookPart!.WorksheetParts.Single();
                VmlDrawingPart vmlPart = worksheetPart.AddNewPart<VmlDrawingPart>();
                string relationshipId = worksheetPart.GetIdOfPart(vmlPart);
                worksheetPart.Worksheet!.Append(new LegacyDrawing { Id = relationshipId });
                XNamespace v = "urn:schemas-microsoft-com:vml";
                XNamespace x = "urn:schemas-microsoft-com:office:excel";
                var vml = new XDocument(
                    new XElement(v + "xml",
                        new XElement(v + "shape",
                            new XElement(x + "ClientData",
                                new XAttribute("ObjectType", "Checkbox"),
                                new XElement(x + "Row", "1"),
                                new XElement(x + "Column", "0")))));
                using Stream stream = vmlPart.GetStream(FileMode.Create, FileAccess.Write);
                vml.Save(stream);
            });
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(2));

            Assert.Contains("form controls", exception.Message);
            Assert.Equal("Keep", sheet.Cell(2, 1).GetValue<string>());
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            Assert.Single(snapshot.Worksheet("Data").VmlDrawingParts);
        }

        [Fact]
        public void Test_StructuralRows_RemapsNormalAndCustomViewSelections() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(5, 1).SetValue(1);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                var normalSelection = new Selection {
                    ActiveCell = "A5",
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A5:B6" }
                };
                var sheetViews = new SheetViews(
                    new SheetView(normalSelection) { WorkbookViewId = 0U });
                SheetData sheetData = worksheet.GetFirstChild<SheetData>()!;
                worksheet.RemoveAllChildren<SheetViews>();
                worksheet.InsertBefore(sheetViews, sheetData);

                var customSelection = new Selection {
                    ActiveCell = "C5",
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "C5:D6" }
                };
                var customView = new CustomSheetView(customSelection) {
                    Guid = "{3CE8878D-FCA0-4DBA-8A9A-5B34EADBFDBD}"
                };
                worksheet.Append(new CustomSheetViews(customView));
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.InsertRows(3);

            (Selection normalSelection, Selection customSelection) = ReadNormalAndCustomViewSelections(document);
            Assert.Equal("A6", normalSelection.ActiveCell!.Value);
            Assert.Equal("A6:B7", normalSelection.SequenceOfReferences!.InnerText);
            Assert.Equal("C6", customSelection.ActiveCell!.Value);
            Assert.Equal("C6:D7", customSelection.SequenceOfReferences!.InnerText);

            sheet.DeleteRows(6);

            (normalSelection, customSelection) = ReadNormalAndCustomViewSelections(document);
            Assert.Equal("A6", normalSelection.ActiveCell!.Value);
            Assert.Equal("A6:B6", normalSelection.SequenceOfReferences!.InnerText);
            Assert.Equal("C6", customSelection.ActiveCell!.Value);
            Assert.Equal("C6:D6", customSelection.SequenceOfReferences!.InnerText);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_PreflightsSavedViewSelections() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(1, 1).SetValue("Keep");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                var selection = new Selection {
                    ActiveCell = $"A{ExcelA1.MaxRows}",
                    SequenceOfReferences = new ListValue<StringValue> {
                        InnerText = $"A{ExcelA1.MaxRows}"
                    }
                };
                var sheetViews = new SheetViews(
                    new SheetView(selection) { WorkbookViewId = 0U });
                SheetData sheetData = worksheet.GetFirstChild<SheetData>()!;
                worksheet.RemoveAllChildren<SheetViews>();
                worksheet.InsertBefore(sheetViews, sheetData);
            });
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            using (SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document)) {
                Selection selection = snapshot.Worksheet("Data").Worksheet!
                    .GetFirstChild<SheetViews>()!.Descendants<Selection>().Single();
                Assert.Equal($"A{ExcelA1.MaxRows}", selection.ActiveCell!.Value);
            }
            Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());
        }

        /// <summary>The selections of the normal and custom sheet views, read from the workbook's current saved package.</summary>
        private static (Selection Normal, Selection Custom) ReadNormalAndCustomViewSelections(ExcelDocument document) {
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            Worksheet worksheet = snapshot.Worksheet("Data").Worksheet!;
            Selection normal = worksheet.GetFirstChild<SheetViews>()!.Descendants<Selection>().Single();
            Selection custom = worksheet.GetFirstChild<CustomSheetViews>()!.Descendants<Selection>().Single();
            return ((Selection)normal.CloneNode(true), (Selection)custom.CloneNode(true));
        }
    }
}
