using System.Globalization;
using OfficeIMO.Excel;
using Xunit;
#if EXCEL_PERFORMANCE_EVIDENCE
using System.Diagnostics;
#endif

namespace OfficeIMO.Tests;

public sealed class ExcelMarkupCellLookupTests {
    private const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    // An outline level sends the sheet to the DOM reader, which keeps every cell as markup; the fast reader keeps
    // formula cells as markup.
    private const string Outline = " outlineLevel=\"1\"";

    [Theory]
    [InlineData(Outline, false)]
    [InlineData("", true)]
    public void OrderedMarkupRowFindsEachCellAndNothingInItsGaps(string rowAttributes, bool formulas) {
        int[] columns = { 1, 2, 3, 5, 8, 13, 21, 34, 55, 89, 144 };
        var cells = new StringBuilder();
        foreach (int column in columns) {
            string formula = formulas ? $"<f>{column}*10</f>" : string.Empty;
            cells.Append($"<c r=\"{ExcelA1.CellReference(1, column)}\">{formula}<v>{column * 10}</v></c>");
        }
        using ExcelDocument document = Load($"<row r=\"1\"{rowAttributes}>{cells}</row>");
        ExcelSheet sheet = document.Sheets[0];
        ExcelGridRow row = sheet.GetOrCreateSheetData().FindRow(1)!;
        Assert.True(row.HasOrderedCells);
        Assert.Equal(0, row.CompactCount);
        Assert.Equal(columns.Length, row.MarkupCells.Count);

        for (int column = 1; column <= 150; column++) {
            bool present = Array.IndexOf(columns, column) >= 0;
            Assert.Equal(present, sheet.TryGetCellText(1, column, out string text));
            Assert.Equal(present ? (column * 10).ToString(CultureInfo.InvariantCulture) : string.Empty, text);
            Assert.Equal(present ? ExcelA1.CellReference(1, column) : null, row.FindMarkupCell(column)?.Reference);
            int following = columns.FirstOrDefault(_ => _ > column);
            Assert.Equal(following == 0 ? null : ExcelA1.CellReference(1, following), row.FindFollowingMarkupCell(column)?.Reference);
        }
    }

    [Theory]
    [InlineData(Outline)]
    [InlineData("")]
    public void UnorderedAndImplicitCellsAreFoundWhereTheReadRulePlacesThem(string rowAttributes) {
        // A1 comes after C1, and the cell without a reference follows A1, so it is B1.
        using ExcelDocument document = Load($"<row r=\"1\"{rowAttributes}><c r=\"C1\"><v>3</v></c><c r=\"A1\"><v>1</v></c>"
            + "<c><v>2</v></c><c r=\"E1\"><v>5</v></c></row>");
        ExcelSheet sheet = document.Sheets[0];
        Assert.False(sheet.GetOrCreateSheetData().FindRow(1)!.HasOrderedCells);

        Assert.Equal(new[] { "1", "2", "3", null, "5", null }, ReadRow(sheet, 6));
    }

    [Fact]
    public void AReadThatExpandsACellDoesNotChangeWhatAnotherReaderFinds() {
        // Odd columns hold formulas, kept as markup; reading the rich text of a plain cell between them adds markup.
        const int columns = 400;
        var cells = new StringBuilder();
        for (int column = 1; column <= columns; column++) {
            string formula = column % 2 == 1 ? $"<f>{column}*10</f>" : string.Empty;
            cells.Append($"<c r=\"{ExcelA1.CellReference(1, column)}\">{formula}<v>{column * 10}</v></c>");
        }
        string xml = $"<row r=\"1\">{cells}</row>";
        for (int round = 0; round < 20; round++) {
            using ExcelDocument document = Load(xml);
            ExcelSheet sheet = document.Sheets[0];
            ExcelGridRow row = sheet.GetOrCreateSheetData().FindRow(1)!;
            Parallel.For(0, 8, worker => {
                for (int step = 0; step < columns; step++) {
                    int column = 1 + (step * 37 + worker * 50) % columns;
                    if (column % 2 == 0) sheet.GetRichText(1, column);
                    else Assert.Equal(ExcelA1.CellReference(1, column), row.FindMarkupCell(column)?.Reference);
                }
            });
        }
    }

    [Fact]
    public void OrderedRowFindsACellWithoutAReferenceByItsPlace() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelGridRow row = sheet.GetOrCreateSheetData().AppendRow();
        row.RowIndex = 1;
        ExcelGridCell first = row.AppendCell("A1");
        ExcelGridCell implicitCell = row.AddMarkupCell(row.Markup.CreateElement(row.Markup.NamespaceId, "c"));
        ExcelGridCell third = row.AppendCell("C1");
        Assert.True(row.HasOrderedCells);

        Assert.Same(first, row.FindMarkupCell(1));
        Assert.Same(implicitCell, row.FindMarkupCell(2));
        Assert.Same(third, row.FindMarkupCell(3));
        Assert.Null(row.FindMarkupCell(4));
        Assert.Same(implicitCell, row.FindFollowingMarkupCell(1));
        Assert.Same(third, row.FindFollowingMarkupCell(2));
        Assert.Null(row.FindFollowingMarkupCell(3));
    }

    [Fact]
    public void CellsMovedOrRenamedOutOfColumnOrderAreStillFound() {
        using ExcelDocument document = Load($"<row r=\"1\"{Outline}><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>2</v></c>"
            + "<c r=\"C1\"><v>3</v></c><c r=\"D1\"><v>4</v></c></row>");
        ExcelSheet sheet = document.Sheets[0];
        ExcelGridRow row = sheet.GetOrCreateSheetData().FindRow(1)!;
        Assert.Equal(new[] { "1", "2", "3", "4", null, null }, ReadRow(sheet, 6));

        row.MarkupCells[1].Reference = "F1";
        Assert.Equal(new[] { "1", null, "3", "4", null, "2" }, ReadRow(sheet, 6));
        row.MarkupCells[1].Reference = "B1";
        Assert.Equal(new[] { "1", "2", "3", "4", null, null }, ReadRow(sheet, 6));

        row.Append(row.MarkupCells[0]);
        Assert.Equal(new[] { "B1", "C1", "D1", "A1" }, row.MarkupCells.Select(_ => _.Reference));
        Assert.Equal(new[] { "1", "2", "3", "4", null, null }, ReadRow(sheet, 6));
    }

    [Fact]
    public void OrderedMarkupRowLookupsFollowWritesAndColumnEdits() {
        using ExcelDocument document = Load($"<row r=\"1\"{Outline}><c r=\"A1\"><v>1</v></c><c r=\"C1\"><v>3</v></c>"
            + "<c r=\"E1\"><v>5</v></c></row>");
        ExcelSheet sheet = document.Sheets[0];

        sheet.Cell(1, 4).Value(4d);
        sheet.Cell(1, 2).Value(2d);
        sheet.Cell(1, 7).Value(7d);
        Assert.Equal(new[] { "1", "2", "3", "4", "5", null, "7", null }, ReadRow(sheet, 8));

        sheet.InsertColumns(3, 2);
        Assert.Equal(new[] { "1", "2", null, null, "3", "4", "5", null, "7", null }, ReadRow(sheet, 10));

        sheet.DeleteColumns(1);
        string?[] expected = { "2", null, null, "3", "4", "5", null, "7", null };
        Assert.Equal(expected, ReadRow(sheet, 9));
        Assert.True(sheet.GetOrCreateSheetData().FindRow(1)!.HasOrderedCells);

        using var reloaded = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(expected, ReadRow(reloaded.Sheets[0], 9));
    }

    [Fact]
    public void CellsThatShareAColumnReadTheFirstOnceTheRowIsInOrder() {
        using ExcelDocument document = Load($"<row r=\"1\"{Outline}><c r=\"B1\"><v>21</v></c><c r=\"A1\"><v>1</v></c>"
            + "<c r=\"B1\"><v>22</v></c></row>");
        ExcelSheet sheet = document.Sheets[0];
        ExcelGridRow row = sheet.GetOrCreateSheetData().FindRow(1)!;
        Assert.False(row.HasOrderedCells);
        Assert.Equal(new[] { "1", "21", null }, ReadRow(sheet, 3));

        // A write puts the row in column order, as Excel's recovery does, keeping cells that share a column as read.
        sheet.Cell(1, 5).Value(5d);
        Assert.True(row.HasOrderedCells);
        Assert.Equal(new[] { "A1", "B1", "B1", "E1" }, row.MarkupCells.Select(_ => _.Reference));
        Assert.Equal(new[] { "1", "21", null, null, "5" }, ReadRow(sheet, 5));
    }

#if EXCEL_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
    [Trait("Category", "ExcelPerformanceEvidence")]
#endif
    [Fact]
    public void ReadingEveryCellOfWideMarkupRowsDoesNotWalkTheRowPerCell() {
#if EXCEL_PERFORMANCE_EVIDENCE
        const int columns = 16_000;
#else
        const int columns = 64;
#endif
        const int rows = 2;
        var sheetData = new StringBuilder();
        for (int row = 1; row <= rows; row++) {
            sheetData.Append($"<row r=\"{row}\"{Outline}>");
            for (int column = 1; column <= columns; column++) {
                sheetData.Append($"<c r=\"{ExcelA1.CellReference(row, column)}\"><v>{row * 100_000 + column}</v></c>");
            }
            sheetData.Append("</row>");
        }
        using ExcelDocument document = Load(sheetData.ToString());
        ExcelSheet sheet = document.Sheets[0];
        Assert.Equal(0, sheet.GetOrCreateSheetData().FindRow(1)!.CompactCount);
#if EXCEL_PERFORMANCE_EVIDENCE
        var stopwatch = Stopwatch.StartNew();
#endif

        for (int row = 1; row <= rows; row++) {
            for (int column = 1; column <= columns; column++) {
                Assert.True(sheet.TryGetCellText(row, column, out string text));
                Assert.Equal((row * 100_000 + column).ToString(CultureInfo.InvariantCulture), text);
            }
        }

#if EXCEL_PERFORMANCE_EVIDENCE
        stopwatch.Stop();
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(1), $"Reading {rows * columns} markup cells took {stopwatch.Elapsed}.");
#endif
    }

    private static string?[] ReadRow(ExcelSheet sheet, int columns) {
        var texts = new string?[columns];
        for (int column = 1; column <= columns; column++) {
            if (sheet.TryGetCellText(1, column, out string text)) texts[column - 1] = text;
        }
        return texts;
    }

    private static ExcelDocument Load(string sheetData) {
        byte[] package;
        using (var created = ExcelDocument.Create()) {
            created.AddSheet("Data");
            package = created.ToBytes();
        }
        package = PackageEntries.Replace(package, "xl/worksheets/sheet1.xml",
            $"<worksheet xmlns=\"{MainNamespace}\"><sheetData>{sheetData}</sheetData></worksheet>");
        return ExcelDocument.Load(new MemoryStream(package));
    }
}
