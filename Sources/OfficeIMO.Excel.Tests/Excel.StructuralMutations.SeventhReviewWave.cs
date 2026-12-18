using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using ExcelTableStyle = OfficeIMO.Excel.ExcelTableStyle;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_RangeMove_RejectsPartiallyOverlappingFormulaReference(bool crossSheet) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelSheet formulaSheet = crossSheet ? document.AddSheet("Summary") : sheet;
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(1, 2).Value(2);
            formulaSheet.Cell(3, 1).Formula(crossSheet ? "SUM(Data!A1:B1)" : "SUM(A1:B1)");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.PlanMoveRange("A1", "D1"));

            Assert.Contains("partially overlapping", exception.Message);
            Assert.Equal(1d, sheet.Cell(1, 1).GetValue<double>());
            Assert.Equal(crossSheet ? "SUM(Data!A1:B1)" : "SUM(A1:B1)", Assert.Single(formulaSheet.GetFormulaCells()).Formula);
        }

        [Fact]
        public void Test_RangeMove_RemapsCellBackedConnectionParameter() {
            using var source = ExcelDocument.Create();
            source.AddSheet("Data").Cell(5, 1).Value(1);
            using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                ConnectionsPart connectionsPart = package.WorkbookPart!.AddNewPart<ConnectionsPart>();
                connectionsPart.Connections = new Connections(
                    new Connection(
                        new Parameters(new Parameter {
                            Name = "Input",
                            ParameterType = ParameterValues.Cell,
                            Cell = "A5"
                        }) { Count = 1U }) {
                        Id = 1U,
                        Name = "Query",
                        Type = 5U,
                        RefreshedVersion = 7
                    });
                QueryTablePart queryTablePart = package.WorkbookPart.WorksheetParts.Single().AddNewPart<QueryTablePart>();
                queryTablePart.QueryTable = new QueryTable {
                    Name = "Query",
                    ConnectionId = 1U
                };
            });
            ExcelSheet sheet = document["Data"];

            sheet.Range("A5").MoveTo("B5");

            using var snapshot = SdkPackageSnapshot.Open(document);
            Parameter parameter = snapshot.WorkbookPart.ConnectionsPart!.Connections!.Descendants<Parameter>().Single();
            Assert.Equal("B5", parameter.Cell!.Value);
        }

        [Fact]
        public void Test_CellInsertion_PreflightsDrawingMarkerCapacity() {
            using (var document = CreateWithDrawingMarker(row: 1, column: ExcelA1.MaxColumns)) {
                ExcelSheet sheet = document["Data"];

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => sheet.PlanInsertCells("A1", ExcelCellShiftDirection.Right));

                Assert.Contains("column limit", exception.Message);
            }

            using (var document = CreateWithDrawingMarker(row: ExcelA1.MaxRows, column: 1)) {
                ExcelSheet sheet = document["Data"];

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => sheet.PlanInsertCells("A1", ExcelCellShiftDirection.Down));

                Assert.Contains("row limit", exception.Message);
            }
        }

        [Fact]
        public void Test_RangeBasedTableWrapper_RemainsStableAfterResizeAndSchemaChange() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("A");
            sheet.Cell(1, 2).Value("B");
            sheet.Cell(2, 1).Value(1);
            sheet.Cell(2, 2).Value(2);
            sheet.AddTable("A1:B2", true, "Sales", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(1, 5).Value("X");
            sheet.Cell(1, 6).Value("Y");
            sheet.Cell(2, 5).Value(1);
            sheet.Cell(2, 6).Value(2);
            sheet.AddTable("E1:F2", true, "Costs", ExcelTableStyle.TableStyleMedium2);

            ExcelTable table = sheet.Table("A1:B2")
                .Resize("A1:C2")
                .SetSchema(new[] { "A", "B", "C" }, "A1:C3")
                .Style(ExcelTableStyle.TableStyleMedium4);
            ExcelTable schemaTable = sheet.Table("E1:F2")
                .SetSchema(new[] { "Net", "Tax", "Gross" }, "E1:G2")
                .Style(ExcelTableStyle.TableStyleMedium4);

            Assert.Equal("Sales", table.NameOrRange);
            Assert.Equal("A1:C3", table.Range);
            Assert.Equal("Costs", schemaTable.NameOrRange);
            Assert.Equal("E1:G2", schemaTable.Range);
            Assert.Equal(new[] { "A", "B", "C" }, document.GetTables().Single(item => item.Name == "Sales").Columns.Select(column => column.Name));
            Assert.Equal(new[] { "Net", "Tax", "Gross" }, document.GetTables().Single(item => item.Name == "Costs").Columns.Select(column => column.Name));
        }

        [Fact]
        public void Test_IgnoredErrorRemoval_PreservesDisjointReferencesInSameRegion() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelIgnoredErrorKinds errors = ExcelIgnoredErrorKinds.NumberStoredAsText | ExcelIgnoredErrorKinds.FormulaRange;
            sheet.AddIgnoredErrorRegion(new[] { "A1", "Z1" }, errors);

            Assert.Equal(1, sheet.RemoveIgnoredErrorRegions("A1"));

            ExcelIgnoredErrorRegionInfo remaining = Assert.Single(sheet.GetIgnoredErrorRegions());
            Assert.Equal(new[] { "Z1" }, remaining.Ranges);
            Assert.Equal(errors, remaining.Errors);
        }

        [Fact]
        public void Test_TableRename_PreservesLetAndLambdaLexicalBindings() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Amount");
            sheet.Cell(2, 1).Value(1);
            sheet.AddTable("A1:A2", true, "Input", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(4, 1).Formula("LET(Input,1,Input)");
            sheet.Cell(5, 1).Formula("Input+LET(Input,1,Input)");
            sheet.Cell(6, 1).Formula("LET(Input,1,SUM(Input[Amount])+Input)");
            sheet.Cell(7, 1).Formula("LAMBDA(Input,Input)(1)");

            sheet.RenameTable("Input", "Ledger");

            string[] formulas = sheet.GetFormulaCells().OrderBy(item => item.CellReference).Select(item => item.Formula).ToArray();
            Assert.Equal("_xlfn.LET(_xlpm.Input,1,_xlpm.Input)", formulas[0]);
            Assert.Equal("Ledger+_xlfn.LET(_xlpm.Input,1,_xlpm.Input)", formulas[1]);
            Assert.Equal("_xlfn.LET(_xlpm.Input,1,SUM(Ledger[Amount])+_xlpm.Input)", formulas[2]);
            Assert.Equal("_xlfn.LAMBDA(_xlpm.Input,_xlpm.Input)(1)", formulas[3]);
        }

        [Fact]
        public void Test_FormulaInspection_ToleratesOversizedCellMetadataIndex() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.SetArrayFormula("A1:A2", "ROW(A1:A2)");
            ExcelGridCell owner = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "A1");
            owner.CellMetadataIndex = uint.MaxValue;

            ExcelFormulaCellInfo formula = Assert.Single(sheet.GetFormulaCells());

            Assert.Equal(uint.MaxValue, formula.Array!.MetadataIndex);
            Assert.False(formula.Array.IsDynamic);
        }

        [Fact]
        public void Test_AutoFilterCriteria_NormalizeEquivalentLocalRanges() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Range("A1:C3").AutoFilter().Column(0).Blanks();

            sheet.Range("  $A$1:$C$3  ").AutoFilter().Column(2).TopBottom(5);

            ExcelAutoFilterInfo filter = Assert.Single(sheet.GetAutoFilters());
            Assert.Equal("A1:C3", filter.Range);
            Assert.Equal(new uint[] { 0U, 2U }, filter.Columns.Select(column => column.ColumnOffset).OrderBy(value => value));
        }

        private static ExcelDocument CreateWithDrawingMarker(int row, int column) {
            using var source = ExcelDocument.Create();
            source.AddSheet("Data");
            return SdkPackageSnapshot.EditAndLoad(source, package => {
                DrawingsPart drawingsPart = package.WorkbookPart!.WorksheetParts.Single().AddNewPart<DrawingsPart>();
                drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId((column - 1).ToString()),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId((row - 1).ToString()),
                        new Xdr.RowOffset("0")));
            });
        }
    }
}
