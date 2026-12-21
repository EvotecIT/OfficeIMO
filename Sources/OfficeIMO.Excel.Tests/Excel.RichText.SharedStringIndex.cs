using System.Reflection;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void GetRichText_ReadsEachSharedStringItemByIndex() {
            using MemoryStream package = CreateRichSharedStringIndexWorkbook(5,
                (1, 1, 4), (1, 2, 0), (1, 3, 2), (2, 1, 2), (2, 2, 7));
            using ExcelDocument document = ExcelDocument.Load(package);
            ExcelSheet sheet = document.Sheets[0];

            AssertRichSharedStringItem(sheet.Cell(1, 1).GetRichText(), 4);
            AssertRichSharedStringItem(sheet.Cell(1, 2).GetRichText(), 0);
            AssertRichSharedStringItem(sheet.Cell(1, 3).GetRichText(), 2);
            AssertRichSharedStringItem(sheet.Cell(2, 1).GetRichText(), 2);
            Assert.Empty(sheet.Cell(2, 2).GetRichText());

            ExcelVisualCell[] visualCells = sheet.Range("A1:C2").CreateVisualSnapshot().Cells.ToArray();
            Assert.Equal("Item 4", visualCells.Single(_ => _.Row == 1 && _.Column == 1).RichTextRuns[0].Text);
            Assert.Equal("Item 0", visualCells.Single(_ => _.Row == 1 && _.Column == 2).RichTextRuns[0].Text);
            Assert.Equal("Item 2", visualCells.Single(_ => _.Row == 2 && _.Column == 1).RichTextRuns[0].Text);

            // Rewriting a cell appends a plain string to the table after the items were read.
            sheet.Cell(1, 2).Value("Rewritten");

            Assert.Empty(sheet.Cell(1, 2).GetRichText());
            Assert.True(sheet.TryGetCellText(1, 2, out string rewritten));
            Assert.Equal("Rewritten", rewritten);
            AssertRichSharedStringItem(sheet.Cell(1, 1).GetRichText(), 4);
            AssertRichSharedStringItem(sheet.Cell(2, 1).GetRichText(), 2);
        }

        [Fact]
        public void GetRichText_FollowsSharedStringItemsAddedOrRemovedAfterALookup() {
            using MemoryStream package = CreateRichSharedStringIndexWorkbook(3,
                (1, 1, 0), (1, 2, 1), (1, 3, 2), (1, 4, 3));
            using ExcelDocument document = ExcelDocument.Load(package);
            ExcelSheet sheet = document.Sheets[0];
            for (int column = 1; column <= 3; column++) {
                AssertRichSharedStringItem(sheet.Cell(1, column).GetRichText(), column - 1);
            }
            Assert.Empty(sheet.Cell(1, 4).GetRichText());

            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode table = ExcelPartRef.Workbook(document).WorkbookSharedStrings.Root;
            OfficeXmlNode item = table.Append(table.CreateElement(ns, "si"));
            OfficeXmlNode run = item.Append(item.CreateElement(ns, "r"));
            run.Append(run.CreateElement(ns, "t")).SetInnerText("Added");

            Assert.Equal("Added", Assert.Single(sheet.Cell(1, 4).GetRichText()).Text);

            table.Child(ns, "si").Remove();

            AssertRichSharedStringItem(sheet.Cell(1, 1).GetRichText(), 1);
            AssertRichSharedStringItem(sheet.Cell(1, 2).GetRichText(), 2);
            Assert.Equal("Added", Assert.Single(sheet.Cell(1, 3).GetRichText()).Text);
            Assert.Empty(sheet.Cell(1, 4).GetRichText());
        }

        [Fact]
        public void GetRichText_ListsSharedStringItemsOncePerTableEdit() {
            const int rows = 20;
            const int columns = 10;
            var cells = new List<(int Row, int Column, int Index)>();
            for (int row = 1; row <= rows; row++) {
                for (int column = 1; column <= columns; column++) {
                    cells.Add((row, column, (row - 1) * columns + column - 1));
                }
            }
            using MemoryStream package = CreateRichSharedStringIndexWorkbook(rows * columns, cells.ToArray());
            using ExcelDocument document = ExcelDocument.Load(package);
            ExcelSheet sheet = document.Sheets[0];
            FieldInfo itemsField = typeof(ExcelDocument).GetField("_sharedStringItems", BindingFlags.Instance | BindingFlags.NonPublic)!;

            AssertRichSharedStringItem(sheet.Cell(1, 1).GetRichText(), 0);
            object? listed = itemsField.GetValue(document);
            Assert.NotNull(listed);
            foreach ((int row, int column, int index) in cells) {
                AssertRichSharedStringItem(sheet.Cell(row, column).GetRichText(), index);
            }
            Assert.Same(listed, itemsField.GetValue(document));

            sheet.Cell(rows + 1, 1).Value("Appended");

            AssertRichSharedStringItem(sheet.Cell(rows, columns).GetRichText(), rows * columns - 1);
            object? relisted = itemsField.GetValue(document);
            Assert.NotSame(listed, relisted);
            AssertRichSharedStringItem(sheet.Cell(1, 2).GetRichText(), 1);
            Assert.Same(relisted, itemsField.GetValue(document));
        }

        private static void AssertRichSharedStringItem(IReadOnlyList<ExcelRichTextRun> runs, int index) {
            Assert.Equal(2, runs.Count);
            Assert.Equal("Item " + index, runs[0].Text);
            Assert.True(runs[0].Bold);
            Assert.Equal(" of the table", runs[1].Text);
            Assert.False(runs[1].Bold);
        }

        private static MemoryStream CreateRichSharedStringIndexWorkbook(int itemCount, params (int Row, int Column, int Index)[] cells) {
            var stream = new MemoryStream();
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook)) {
                WorkbookPart workbookPart = spreadsheet.AddWorkbookPart();
                WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                var sheetData = new SheetData();
                foreach (IGrouping<int, (int Row, int Column, int Index)> row in cells.GroupBy(_ => _.Row).OrderBy(_ => _.Key)) {
                    sheetData.Append(new Row(row.OrderBy(_ => _.Column).Select(_ => new Cell {
                        CellReference = ExcelA1.CellReference(_.Row, _.Column),
                        DataType = CellValues.SharedString,
                        CellValue = new CellValue(_.Index.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    })) { RowIndex = (uint)row.Key });
                }
                worksheetPart.Worksheet = new Worksheet(sheetData);
                SharedStringTablePart sharedStrings = workbookPart.AddNewPart<SharedStringTablePart>();
                sharedStrings.SharedStringTable = new SharedStringTable(Enumerable.Range(0, itemCount).Select(_ => new SharedStringItem(
                    new Run(new RunProperties(new Bold()), new Text("Item " + _)),
                    new Run(new Text(" of the table") { Space = SpaceProcessingModeValues.Preserve }))));
                workbookPart.Workbook = new Workbook(new Sheets(new Sheet { Name = "Data", SheetId = 1U, Id = workbookPart.GetIdOfPart(worksheetPart) }));
            }
            stream.Position = 0;
            return stream;
        }
    }
}
