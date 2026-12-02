using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_TableSchema_RewritesWorksheetChartExAndChartsheetFormulaRoots() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(1, 1).SetValue("Amount");
            sourceSheet.Cell(2, 1).SetValue(10);
            sourceSheet.AddTable("A1:A2", true, "Sales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                DrawingsPart worksheetDrawings = package.WorkbookPart!.WorksheetParts.Single().AddNewPart<DrawingsPart>();
                worksheetDrawings.WorksheetDrawing = new Xdr.WorksheetDrawing();
                ExtendedChartPart extendedPart = worksheetDrawings.AddNewPart<ExtendedChartPart>();
                extendedPart.ChartSpace = new Cx.ChartSpace(new Cx.Formula("SUM(Sales[Amount])"));

                AddChartsheetClassicFormula(package, "Chart", "SUM(Sales[Amount])");
            });
            ExcelSheet sheet = document.GetSheet("Data");

            Assert.Equal("Orders", sheet.RenameTable("Sales", "Orders"));
            sheet.SetTableSchema("Orders", new[] { "Net" });

            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            OpenXmlElement extendedFormula = Assert.Single(Assert.Single(snapshot.Worksheet("Data").DrawingsPart!.ExtendedChartParts)
                .ChartSpace!.Descendants(), element => element.LocalName == "f");
            Sheet chartEntry = snapshot.WorkbookPart.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name?.Value == "Chart");
            var chartsheetPart = (ChartsheetPart)snapshot.WorkbookPart.GetPartById(chartEntry.Id!.Value!);
            C.Formula chartsheetFormula = Assert.Single(chartsheetPart.DrawingsPart!.ChartParts)
                .ChartSpace!.Descendants<C.Formula>().Single();
            Assert.Equal("SUM(Orders[Net])", extendedFormula.InnerText);
            Assert.Equal("SUM(Orders[Net])", chartsheetFormula.Text);
        }

        [Fact]
        public void Test_FormulaSyntaxTree_ParsesExternalQualifiedNamesBeforeStructuredSelectors() {
            const string formula = "[Book.xlsx]Sheet1!Rate+[Book.xlsx]Sheet1!TaxRate";

            ExcelFormulaSyntaxTree tree = ExcelFormulaSyntaxTree.Parse(formula);

            Assert.Equal(
                new[] { "[Book.xlsx]Sheet1!Rate", "[Book.xlsx]Sheet1!TaxRate" },
                tree.Nodes.OfType<ExcelFormulaNameSyntax>().Select(node => node.Name).ToArray());
            Assert.Empty(tree.Nodes.OfType<ExcelFormulaStructuredReferenceSyntax>());
            Assert.Equal(
                "[Book.xlsx]Sheet1!Rate2026+[Book.xlsx]Sheet1!TaxRate",
                tree.RewriteNames(name => name == "[Book.xlsx]Sheet1!Rate"
                    ? "[Book.xlsx]Sheet1!Rate2026"
                    : name));
            Assert.Equal(formula, tree.RewriteStructuredReferences((_, _) => "BROKEN"));
        }

        [Fact]
        public void Test_StructuralColumns_RemoveStaleRowSpans() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet insertSheet = document.AddSheet("Insert");
            insertSheet.Cell(1, 1).SetValue("A");
            insertSheet.Cell(1, 2).SetValue("B");
            insertSheet.Cell(1, 3).SetValue("C");
            insertSheet.Cell(2, 1).SetValue("Unchanged");
            var insertRows = insertSheet.GetWorksheetGridIncludingPendingCells().Rows;
            ExcelGridRow insertedRow = insertRows.Single(row => row.RowIndex == 1U);
            ExcelGridRow unchangedRow = insertRows.Single(row => row.RowIndex == 2U);
            insertedRow.Spans = "1:3";
            unchangedRow.Spans = "1:1";

            insertSheet.InsertColumnsTransactional(2);

            Assert.Null(insertedRow.Spans);
            Assert.Equal("1:1", unchangedRow.Spans);
            Assert.Equal(new[] { "A1", "C1", "D1" },
                insertedRow.Cells().Select(cell => cell.Reference).ToArray());

            ExcelSheet deleteSheet = document.AddSheet("Delete");
            deleteSheet.Cell(1, 1).SetValue("A");
            deleteSheet.Cell(1, 2).SetValue("B");
            deleteSheet.Cell(1, 3).SetValue("C");
            ExcelGridRow deletedRow = Assert.Single(deleteSheet.GetWorksheetGridIncludingPendingCells().Rows);
            deletedRow.Spans = "1:3";

            deleteSheet.DeleteColumnsTransactional(1);

            Assert.Null(deletedRow.Spans);
            Assert.Equal(new[] { "A1", "B1" },
                deletedRow.Cells().Select(cell => cell.Reference).ToArray());
        }

        private static void AddChartsheetClassicFormula(
            SpreadsheetDocument package,
            string sheetName,
            string formula) {
            WorkbookPart workbookPart = package.WorkbookPart!;
            ChartsheetPart chartsheetPart = workbookPart.AddNewPart<ChartsheetPart>();
            DrawingsPart drawingsPart = chartsheetPart.AddNewPart<DrawingsPart>();
            drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing();
            chartsheetPart.Chartsheet = new Chartsheet(
                new DocumentFormat.OpenXml.Spreadsheet.Drawing {
                    Id = chartsheetPart.GetIdOfPart(drawingsPart)
                });
            Sheets sheets = workbookPart.Workbook!.Sheets!;
            uint nextSheetId = sheets.Elements<Sheet>()
                .Max(sheet => sheet.SheetId?.Value ?? 0U) + 1U;
            sheets.Append(new Sheet {
                Id = workbookPart.GetIdOfPart(chartsheetPart),
                SheetId = nextSheetId,
                Name = sheetName
            });

            ChartPart chartPart = drawingsPart.AddNewPart<ChartPart>();
            var chartFormula = new C.Formula(formula);
            chartPart.ChartSpace = new C.ChartSpace(
                new C.Chart(
                    new C.PlotArea(
                        new C.LineChart(
                            new C.Grouping { Val = C.GroupingValues.Standard },
                            new C.LineChartSeries(
                                new C.Index { Val = 0U },
                                new C.Order { Val = 0U },
                                new C.Values(new C.NumberReference(chartFormula)))))));
        }
    }
}
