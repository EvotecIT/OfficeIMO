using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MaterializesSharedFormulasWithImplicitCellReferences() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            ExcelGridRow firstRow = grid.AppendRow();
            firstRow.RowIndex = 2U;
            firstRow.Append(new ExcelGridCell { Reference = "A2", ValueText = "1" });
            firstRow.Append(new ExcelGridCell {
                CellFormula = new ExcelGridFormula("A2*2") {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = 71U,
                    Reference = "B2:B3"
                }
            });
            ExcelGridRow secondRow = grid.AppendRow();
            secondRow.RowIndex = 3U;
            secondRow.Append(new ExcelGridCell { Reference = "A3", ValueText = "2" });
            secondRow.Append(new ExcelGridCell {
                CellFormula = new ExcelGridFormula { FormulaType = ExcelFormulaKind.Shared, SharedIndex = 71U }
            });

            sheet.InsertRows(2);

            ExcelGridFormula[] formulas = ExcelWorksheetScan.CellFormulas(grid).ToArray();
            Assert.Equal(new[] { "A3*2", "A4*2" }, formulas.Select(formula => formula.Text).ToArray());
            Assert.All(formulas, formula => {
                Assert.Null(formula.FormulaType);
                Assert.Null(formula.SharedIndex);
                Assert.True(formula.CalculateCell!.Value);
            });
        }

        [Fact]
        public void Test_StructuralRows_DoesNotPreflightAbsoluteTwoCellDrawingAnchors() {
            using var created = ExcelDocument.Create(new MemoryStream());
            AddEleventhWaveChartSheet(created);
            using var document = EditSheetPartAndLoad(created, "Data", part => {
                Xdr.WorksheetDrawing drawing = part.DrawingsPart!.WorksheetDrawing!;
                Xdr.OneCellAnchor oneCellAnchor = Assert.Single(drawing.Elements<Xdr.OneCellAnchor>());
                var anchor = new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId("3"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId((ExcelA1.MaxRows - 1).ToString()),
                        new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(
                        new Xdr.ColumnId("8"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId((ExcelA1.MaxRows - 1).ToString()),
                        new Xdr.RowOffset("0")),
                    oneCellAnchor.GetFirstChild<Xdr.GraphicFrame>()!.CloneNode(true),
                    new Xdr.ClientData()) {
                    EditAs = Xdr.EditAsValues.Absolute
                };
                oneCellAnchor.Remove();
                drawing.Append(anchor);
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(1);

            Xdr.TwoCellAnchor absoluteAnchor = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!
                .Elements<Xdr.TwoCellAnchor>());
            Assert.Equal((ExcelA1.MaxRows - 1).ToString(), absoluteAnchor.FromMarker!.RowId!.Text);
            Assert.Equal((ExcelA1.MaxRows - 1).ToString(), absoluteAnchor.ToMarker!.RowId!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RewritesUnqualifiedExtendedChartFormulasOnlyOnEditedSheet() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(2, 1).SetValue(1);
            created.AddSheet("Other").Cell(2, 1).SetValue(1);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                foreach (WorksheetPart part in package.WorkbookPart!.WorksheetParts) {
                    AppendExtendedChartFormula(part, "A2:A3");
                }
            });
            ExcelSheet data = document["Data"];
            ExcelSheet other = document["Other"];

            data.InsertRows(2);

            Assert.Equal("A3:A4", ReadExtendedChartFormula(data));
            Assert.Equal("A2:A3", ReadExtendedChartFormula(other));
        }

        private static string ReadExtendedChartFormula(ExcelSheet sheet) {
            DrawingsPart drawings = Assert.IsType<DrawingsPart>(sheet.SdkWorksheetPart().DrawingsPart);
            using Stream chart = Assert.Single(drawings.ExtendedChartParts).GetStream();
            System.Xml.Linq.XNamespace cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";
            return Assert.Single(System.Xml.Linq.XDocument.Load(chart).Descendants(cx + "f")).Value;
        }

        private static Cx.Formula AppendExtendedChartFormula(WorksheetPart worksheetPart, string formulaText) {
            DrawingsPart drawingsPart = worksheetPart.DrawingsPart
                ?? worksheetPart.AddNewPart<DrawingsPart>();
            drawingsPart.WorksheetDrawing ??= new Xdr.WorksheetDrawing();
            ExtendedChartPart chartPart = drawingsPart.AddNewPart<ExtendedChartPart>();
            var formula = new Cx.Formula(formulaText);
            chartPart.ChartSpace = new Cx.ChartSpace(formula);
            return formula;
        }
    }
}
