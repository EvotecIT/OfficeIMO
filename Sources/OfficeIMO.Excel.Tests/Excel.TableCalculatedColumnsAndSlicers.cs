using System.Data;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private static ExcelSheet AddSalesTable(ExcelDocument document) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Qty");
            sheet.Cell(1, 3).Value("Price");
            sheet.Cell(1, 4).Value("Total");
            string[] regions = { "North", "South", "East", "North" };
            for (int i = 0; i < regions.Length; i++) {
                sheet.Cell(i + 2, 1).Value(regions[i]);
                sheet.Cell(i + 2, 2).Value((double)(i + 1));
                sheet.Cell(i + 2, 3).Value(10.0 * (i + 1));
            }
            sheet.AddTable("A1:D5", hasHeaderRow: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2);
            return sheet;
        }

        [Fact]
        public void TableCalculatedColumnIsStoredLikeExcelAndFollowsNewRows() {
            string filePath = Path.Combine(_directoryWithFiles, "TableCalculatedColumn.xlsx");
            const string Stored = "Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]";
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = AddSalesTable(document);
                sheet.Table("Sales").CalculatedColumn("Total", "=[@Qty]*[@Price]");

                var rows = new DataTable();
                rows.Columns.Add("Region", typeof(string));
                rows.Columns.Add("Qty", typeof(double));
                rows.Columns.Add("Price", typeof(double));
                rows.Rows.Add("West", 5d, 50d);
                sheet.Table("Sales").AppendDataTable(rows);
                sheet.Table("Sales").Resize("A1:D7");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart part = GetWorksheetPartByName(spreadsheet, "Data");
                TableColumn total = part.TableDefinitionParts.Single().Table!.TableColumns!.Elements<TableColumn>().Last();
                Assert.Equal(Stored, total.CalculatedColumnFormula!.Text);
                Dictionary<string, Cell> cells = part.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                foreach (string reference in new[] { "D2", "D5", "D6", "D7" }) Assert.Equal(Stored, cells[reference].CellFormula!.Text);
                Assert.Equal("10", cells["D2"].CellValue!.Text);
                Assert.Equal("250", cells["D6"].CellValue!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelTableInfo table = Assert.Single(document.GetTables());
                Assert.Equal(new string?[] { null, null, null, Stored }, table.Columns.Select(column => column.CalculatedColumnFormula));
                ExcelSheet sheet = document["Data"];
                sheet.Cell(3, 4).Formula("=7*7");
                sheet.Table("Sales").ClearCalculatedColumn("Total");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart part = GetWorksheetPartByName(spreadsheet, "Data");
                Assert.Null(part.TableDefinitionParts.Single().Table!.TableColumns!.Elements<TableColumn>().Last().CalculatedColumnFormula);
                Dictionary<string, Cell> cells = part.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                // A different formula written over the column is the user's, so clearing the column keeps it.
                Assert.Equal(new[] { "D3" }, cells.Values.Where(cell => cell.CellFormula != null).Select(cell => cell.CellReference!.Value));
                Assert.Equal("7*7", cells["D3"].CellFormula!.Text);
            }
        }

        [Fact]
        public void TableCalculatedColumnMovesRelativeReferencesWithEachRowAndKeepsCaseDifferentOverrides() {
            string filePath = Path.Combine(_directoryWithFiles, "TableCalculatedColumnRelative.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = AddSalesTable(document);
                sheet.Table("Sales").CalculatedColumn("Total", "=B2*C2*$B$2");
                sheet.Table("Sales").Resize("A1:D6");
                sheet.Cell(6, 2).Value(5d);
                sheet.Cell(6, 3).Value(50d);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart part = GetWorksheetPartByName(spreadsheet, "Data");
                Assert.Equal("B2*C2*$B$2", part.TableDefinitionParts.Single().Table!.TableColumns!.Elements<TableColumn>().Last().CalculatedColumnFormula!.Text);
                Dictionary<string, Cell> cells = part.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                for (int row = 2; row <= 6; row++) Assert.Equal($"B{row}*C{row}*$B$2", cells["D" + row].CellFormula!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelSheet sheet = document["Data"];
                sheet.Table("Sales").CalculatedColumn("Total", "=\"Approved\"");
                sheet.Cell(3, 4).Formula("=\"APPROVED\"");
                sheet.Table("Sales").ClearCalculatedColumn("Total");
                Assert.Equal("\"APPROVED\"", sheet.GetFormulaText(3, 4));
                Assert.Null(sheet.GetFormulaText(2, 4));
            }
        }

        [Theory]
        [InlineData("=[@Qty]*[@Price]", "Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]")]
        [InlineData("=[@[Unit Price]]+SUM([Qty])", "Sales[[#This Row],[Unit Price]]+SUM(Sales[Qty])")]
        [InlineData("=IF([@Qty]>1,\"[@Qty]\",Other[Qty])", "IF(Sales[[#This Row],[Qty]]>1,\"[@Qty]\",Other[Qty])")]
        [InlineData("=[1]Rates!B2*[@Qty]", "[1]Rates!B2*Sales[[#This Row],[Qty]]")]
        [InlineData("=[Book.xlsx]Rates!B2+[1]!Rate", "[Book.xlsx]Rates!B2+[1]!Rate")]
        public void TableCalculatedColumnFormulasUseTheQualifiedStoredForm(string formula, string stored) {
            Assert.Equal(stored, ExcelSheet.NormalizeCalculatedColumnFormula("Sales", formula));
        }

        [Fact]
        public void ExcelMadeCalculatedColumnIsReadAndMatchesTheAuthoredForm() {
            string source = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelFormulaCorpus", "table-calculated-column-native.xlsx");
            using ExcelDocument document = ExcelDocument.Load(source, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            ExcelTableColumnInfo total = Assert.Single(document.GetTables()).Columns.Single(column => column.Name == "Total");
            // Excel saved the formula typed as =[@Qty]*[@Price]; OfficeIMO writes the same text for that input.
            Assert.Equal(ExcelSheet.NormalizeCalculatedColumnFormula("Sales", "=[@Qty]*[@Price]"), total.CalculatedColumnFormula);
        }

        [Fact]
        public void TableSlicerIsAuthoredReadAndRemoved() {
            string filePath = Path.Combine(_directoryWithFiles, "TableSlicer.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                AddSalesTable(document);
                ExcelPivotInteractionInfo slicer = document.AddSlicer("Sales", "Region", "Data", new ExcelSlicerViewOptions { Row = 8, Column = 6 });
                Assert.Equal(("Sales", "Region", (string?)null), (slicer.TableName, slicer.SourceName, slicer.PivotTableName));
                Assert.Throws<ArgumentException>(() => document.AddSlicer("Sales", "Missing", "Data"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365).Validate(spreadsheet));
                WorkbookPart workbookPart = spreadsheet.WorkbookPart!;
                SlicerCachePart cachePart = Assert.Single(workbookPart.SlicerCacheParts);
                // Excel keeps a workbook name, evaluating to #N/A, for every slicer cache.
                DefinedName cacheName = Assert.Single(workbookPart.Workbook.DefinedNames!.Elements<DefinedName>(), name => name.Name == cachePart.SlicerCacheDefinition!.Name);
                Assert.Equal("#N/A", cacheName.Text);
                X15.TableSlicerCache binding = Assert.Single(cachePart.SlicerCacheDefinition!.Descendants<X15.TableSlicerCache>());
                Assert.Equal((1U, 1U), (binding.TableId!.Value, binding.Column!.Value));
                X14.SlicerCache cacheReference = Assert.Single(workbookPart.Workbook.Descendants<X15.SlicerCaches>().Single().Elements<X14.SlicerCache>());
                Assert.Equal(workbookPart.GetIdOfPart(cachePart), cacheReference.Id!.Value);
                WorksheetPart sheetPart = GetWorksheetPartByName(spreadsheet, "Data");
                SlicersPart viewPart = Assert.Single(sheetPart.SlicersParts);
                WorksheetExtension listExtension = sheetPart.Worksheet.Descendants<WorksheetExtension>()
                    .Single(extension => extension.Uri == "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}");
                Assert.Equal(sheetPart.GetIdOfPart(viewPart), listExtension.Descendants<X14.SlicerRef>().Single().Id!.Value);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                ExcelPivotInteractionInfo slicer = Assert.Single(document.GetPivotInteractions());
                Assert.Equal(("Slicer_Region", "Sales", "Region", "Data"), (slicer.Name, slicer.TableName, slicer.SourceName, slicer.WorksheetName));
                Assert.True(document.RemovePivotInteraction(slicer.Name));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Empty(spreadsheet.WorkbookPart!.SlicerCacheParts);
                Assert.DoesNotContain(spreadsheet.WorkbookPart.Workbook.DefinedNames?.Elements<DefinedName>() ?? Enumerable.Empty<DefinedName>(), name => name.Text == "#N/A");
                Assert.Empty(spreadsheet.WorkbookPart.Workbook.Descendants<X15.SlicerCaches>().SelectMany(list => list.Elements<X14.SlicerCache>()));
                WorksheetPart sheetPart = GetWorksheetPartByName(spreadsheet, "Data");
                Assert.Empty(sheetPart.SlicersParts);
                Assert.Empty(sheetPart.Worksheet.Descendants<X14.SlicerRef>());
            }
        }

        [Fact]
        public void TableSlicersGoWithTheirTableWorksheet() {
            using ExcelDocument document = ExcelDocument.Create();
            AddSalesTable(document);
            document.AddSheet("Dashboard");
            document.AddSlicer("Sales", "Region", "Dashboard");
            document.RemoveSheet("Data");
            Assert.Empty(document.GetPivotInteractions());
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void TableResizeKeepsTheColumnsSlicersUse() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = AddSalesTable(document);
            document.AddSlicer("Sales", "Price", "Data", new ExcelSlicerViewOptions { Row = 8, Column = 6 });

            Assert.Throws<InvalidOperationException>(() => sheet.ResizeTable("Sales", "A1:B5"));
            Assert.Equal("A1:D5", Assert.Single(sheet.GetTables()).Range);

            Assert.Equal(new[] { "Region", "Qty", "Price" }, sheet.ResizeTable("Sales", "A1:C5").Select(column => column.Name));
            Assert.Equal("Price", Assert.Single(document.GetPivotInteractions()).SourceName);
            Assert.Empty(document.ValidateDocument());
        }
    }
}
