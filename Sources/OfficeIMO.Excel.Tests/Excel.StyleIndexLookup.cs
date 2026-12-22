using System.Globalization;
using System.Reflection;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void StyleLookups_ReadEachCellFormatByIndex() {
            using MemoryStream package = CreateStyleIndexLookupWorkbook(columns: 5);
            using ExcelDocument document = ExcelDocument.Load(package);
            ExcelSheet sheet = document.Sheets[0];

            AssertStyleIndexLookupCells(sheet, "1.5", "1.500", "1.5", "1.5 u", "150.00%");
        }

        [Fact]
        public void StyleLookups_FollowFormatsAppendedOrReplacedAfterALookup() {
            using MemoryStream package = CreateStyleIndexLookupWorkbook(columns: 5);
            using ExcelDocument document = ExcelDocument.Load(package);
            ExcelSheet sheet = document.Sheets[0];
            AssertStyleIndexLookupCells(sheet, "1.5", "1.500", "1.5", "1.5 u", "150.00%");

            // Each edit appends a number format, font or cell format to the stylesheet that was just read.
            ExcelCell first = sheet.Cell(1, 1);
            first.NumberFormat = "0.0000";
            ExcelCell second = sheet.Cell(1, 2);
            second.Bold = true;

            Assert.Equal("1.5000", first.GetFormattedText(CultureInfo.InvariantCulture));
            Assert.Equal("0.0000", first.GetStyle().NumberFormatCode);
            Assert.Equal("1.500", second.GetFormattedText(CultureInfo.InvariantCulture));
            Assert.True(second.GetStyle().Bold);
            ExcelVisualCell[] visualCells = sheet.Range("A1:B1").CreateVisualSnapshot().Cells.ToArray();
            Assert.Equal("0.0000", visualCells.Single(_ => _.Column == 1).Style.NumberFormatCode);
            Assert.True(visualCells.Single(_ => _.Column == 2).Style.Bold);

            // Redefining a named style replaces the cell format its cells already use.
            document.DefineNamedStyle("Lookup", new ExcelStyleDefinition { NumberFormat = "0.0" });
            sheet.ApplyNamedStyle("Lookup", "E1:E1");
            Assert.Equal("1.5", sheet.Cell(1, 5).GetFormattedText(CultureInfo.InvariantCulture));
            document.DefineNamedStyle("Lookup", new ExcelStyleDefinition { NumberFormat = "0.00", Bold = true });

            Assert.Equal("1.50", sheet.Cell(1, 5).GetFormattedText(CultureInfo.InvariantCulture));
            Assert.True(sheet.Cell(1, 5).GetStyle().Bold);
            Assert.True(sheet.Range("E1:E1").CreateVisualSnapshot().Cells.Single().Style.Bold);
        }

        [Fact]
        public void StyleLookups_ListStylesheetEntriesOncePerStylesheetEdit() {
            using MemoryStream package = CreateStyleIndexLookupWorkbook(columns: 5, rows: 20);
            using ExcelDocument document = ExcelDocument.Load(package);
            ExcelSheet sheet = document.Sheets[0];

            Assert.Equal("1.500", sheet.Cell(1, 2).GetFormattedText(CultureInfo.InvariantCulture));
            object? listed = StyleIndexLookupOf(document);
            Assert.NotNull(listed);
            for (int row = 1; row <= 20; row++) {
                for (int column = 1; column <= 5; column++) {
                    sheet.Cell(row, column).GetFormattedText(CultureInfo.InvariantCulture);
                }
            }
            sheet.Range("A1:E20").CreateVisualSnapshot();
            Assert.Same(listed, StyleIndexLookupOf(document));

            ExcelCell cell = sheet.Cell(1, 1);
            cell.NumberFormat = "0.0000";

            Assert.Equal("1.5000", cell.GetFormattedText(CultureInfo.InvariantCulture));
            object? relisted = StyleIndexLookupOf(document);
            Assert.NotNull(relisted);
            Assert.NotSame(listed, relisted);
            Assert.Equal("1.500", sheet.Cell(2, 2).GetFormattedText(CultureInfo.InvariantCulture));
            Assert.Same(relisted, StyleIndexLookupOf(document));
        }

        private static void AssertStyleIndexLookupCells(ExcelSheet sheet, params string[] expected) {
            for (int column = 1; column <= expected.Length; column++) {
                Assert.Equal(expected[column - 1], sheet.Cell(1, column).GetFormattedText(CultureInfo.InvariantCulture));
            }

            ExcelVisualCell[] cells = sheet.Range("A1:E1").CreateVisualSnapshot().Cells.ToArray();
            ExcelCellStyleInfo plain = cells.Single(_ => _.Column == 1).Style;
            ExcelCellStyleInfo bold = cells.Single(_ => _.Column == 3).Style;
            ExcelCellStyleInfo bordered = cells.Single(_ => _.Column == 4).Style;
            Assert.False(plain.Bold);
            Assert.Null(plain.FillColorArgb);
            Assert.Equal("0.000", cells.Single(_ => _.Column == 2).Style.NumberFormatCode);
            Assert.True(bold.Bold);
            Assert.Equal("FFFF0000", bold.FillColorArgb);
            Assert.Equal("thin", bordered.Border?.Left?.Style);
            Assert.Equal("0.0\" u\"", bordered.NumberFormatCode);
            Assert.Equal("0.00%", cells.Single(_ => _.Column == 5).Style.NumberFormatCode);
        }

        private static object? StyleIndexLookupOf(ExcelDocument document) {
            object tree = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document)).Tree!;
            object lookups = typeof(ExcelStylesheet).GetField("StyleLookups", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
            object?[] arguments = { tree, null };
            lookups.GetType().GetMethod("TryGetValue")!.Invoke(lookups, arguments);
            if (arguments[1] is not { } box) return null;
            return box.GetType().GetField("Value")!.GetValue(box);
        }

        // Cell format n of row cells is used by column n + 1: plain, 0.000, bold on a red fill, a custom format with
        // a thin border, and a built-in percentage.
        private static MemoryStream CreateStyleIndexLookupWorkbook(int columns, int rows = 1) {
            const string stylesheet = "<x:styleSheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + "<x:numFmts count=\"2\"><x:numFmt numFmtId=\"164\" formatCode=\"0.000\"/><x:numFmt numFmtId=\"165\" formatCode=\"0.0&quot; u&quot;\"/></x:numFmts>"
                + "<x:fonts count=\"2\"><x:font><x:sz val=\"11\"/><x:name val=\"Calibri\"/></x:font><x:font><x:b/><x:sz val=\"11\"/><x:name val=\"Calibri\"/></x:font></x:fonts>"
                + "<x:fills count=\"3\"><x:fill><x:patternFill patternType=\"none\"/></x:fill><x:fill><x:patternFill patternType=\"gray125\"/></x:fill>"
                + "<x:fill><x:patternFill patternType=\"solid\"><x:fgColor rgb=\"FFFF0000\"/><x:bgColor indexed=\"64\"/></x:patternFill></x:fill></x:fills>"
                + "<x:borders count=\"2\"><x:border><x:left/><x:right/><x:top/><x:bottom/><x:diagonal/></x:border>"
                + "<x:border><x:left style=\"thin\"/><x:right style=\"thin\"/><x:top style=\"thin\"/><x:bottom style=\"thin\"/><x:diagonal/></x:border></x:borders>"
                + "<x:cellStyleXfs count=\"1\"><x:xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></x:cellStyleXfs>"
                + "<x:cellXfs count=\"5\"><x:xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
                + "<x:xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
                + "<x:xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\"/>"
                + "<x:xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyBorder=\"1\"/>"
                + "<x:xf numFmtId=\"10\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></x:cellXfs>"
                + "<x:cellStyles count=\"1\"><x:cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></x:cellStyles>"
                + "</x:styleSheet>";
            var stream = new MemoryStream();
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook)) {
                WorkbookPart workbookPart = spreadsheet.AddWorkbookPart();
                WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                var sheetData = new SheetData();
                for (int row = 1; row <= rows; row++) {
                    sheetData.Append(new Row(Enumerable.Range(1, columns).Select(_ => new Cell {
                        CellReference = ExcelA1.CellReference(row, _),
                        StyleIndex = (uint)(_ - 1),
                        CellValue = new CellValue("1.5")
                    })) { RowIndex = (uint)row });
                }
                worksheetPart.Worksheet = new Worksheet(sheetData);
                workbookPart.AddNewPart<WorkbookStylesPart>().Stylesheet = new Stylesheet(stylesheet);
                workbookPart.Workbook = new Workbook(new Sheets(new Sheet { Name = "Data", SheetId = 1U, Id = workbookPart.GetIdOfPart(worksheetPart) }));
            }
            stream.Position = 0;
            return stream;
        }
    }
}
