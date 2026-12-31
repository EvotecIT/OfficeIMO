using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class ExcelInlineTextCellTests {
    // Every kind of cell the writers read, next to ones that only markup holds: formulas, formatted text, an array
    // with cached results and a formatted blank past the last column of XLS.
    private static readonly string[] BinaryRows = {
        "<c r=\"A1\"><v>1</v></c><c r=\"B1\" s=\"1\" t=\"n\"><v>-2.5E-3</v></c><c r=\"C1\"><v>45000.25</v></c><c r=\"D1\" s=\"1\"/><c r=\"E1\"/>",
        "<c r=\"A2\" t=\"s\"><v>0</v></c><c r=\"B2\" t=\"s\" s=\"1\"><v>1</v></c><c r=\"C2\" t=\"s\"><v>2</v></c><c r=\"D2\" t=\"s\"><v>3</v></c><c r=\"E2\" t=\"s\"><v>99</v></c>",
        "<c r=\"A3\" t=\"b\"><v>1</v></c><c r=\"B3\" t=\"b\"><v>0</v></c><c r=\"C3\" t=\"e\"><v>#DIV/0!</v></c><c r=\"D3\" t=\"e\"><v>#ODD!</v></c><c r=\"E3\" t=\"str\"><v>a_x000D_b</v></c>",
        "<c r=\"A4\" t=\"inlineStr\"><is><t>line_x000D_break</t></is></c><c r=\"B4\" t=\"inlineStr\" s=\"1\"><is><t/></is></c><c r=\"C4\" t=\"inlineStr\"><is><t xml:space=\"preserve\"> x </t></is></c>",
        "<c r=\"A5\"><f>A1*2</f><v>2</v></c><c r=\"B5\"><v>7</v></c><c r=\"C5\" t=\"str\"><f>\"a\"&amp;\"b\"</f><v>ab</v></c><c r=\"D5\"><v>8</v></c>",
        "<c r=\"A6\"><f t=\"array\" ref=\"A6:C6\">A1:C1*2</f><v>2</v></c><c r=\"B6\"><v>-0.005</v></c><c r=\"C6\"><v>90000.5</v></c><c r=\"D6\"><v>4</v></c>",
        "<c r=\"A7\"><v>1</v></c><c r=\"C7\" t=\"str\"><v>last</v></c>",
        "<c r=\"A8\"><f t=\"shared\" ref=\"A8:B8\" si=\"0\">B1+1</f><v>1</v></c><c r=\"B8\"><f t=\"shared\" si=\"0\"/><v>1</v></c><c r=\"C8\"><v>1</v></c><c r=\"KN8\" s=\"1\"/>"
    };

    [Theory]
    [InlineData(ExcelFileFormat.Xls)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void Binary_saves_write_compact_cells_as_the_cells_of_an_xml_tree_and_keep_them_compact(ExcelFileFormat format) {
        using ExcelDocument compact = LoadBinarySheet(string.Empty, BinaryRows);
        using ExcelDocument tree = LoadBinarySheet(TreeOnlyRow, BinaryRows);
        ExcelWorksheetGrid grid = compact.Sheets[0].GetOrCreateSheetData();
        Assert.True(grid.UsesCompactRows);
        Assert.False(tree.Sheets[0].GetOrCreateSheetData().UsesCompactRows);
        int values = CompactValues(grid);
        Assert.InRange(values, 20, int.MaxValue);

        Assert.Equal(BinaryParts(tree, format), BinaryParts(compact, format));

        Assert.True(grid.UsesCompactRows);
        Assert.Equal(values, CompactValues(grid));
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xls, false)]
    [InlineData(ExcelFileFormat.Xlsb, false)]
    [InlineData(ExcelFileFormat.Xls, true)]
    [InlineData(ExcelFileFormat.Xlsb, true)]
    public async Task A_binary_save_that_fails_or_is_cancelled_leaves_the_workbook_as_it_was(ExcelFileFormat format, bool cancel) {
        // The writers have read the rows before the text that is too long for a cell when they refuse it.
        string[] rows = BinaryRows.Append($"<c r=\"A9\"><v>9</v></c><c r=\"B9\" t=\"str\"><v>{new string('n', OverlongLength)}</v></c>").ToArray();
        using ExcelDocument document = LoadBinarySheet(string.Empty, rows);
        using ExcelDocument untouched = LoadBinarySheet(string.Empty, rows);
        ExcelWorksheetGrid grid = document.Sheets[0].GetOrCreateSheetData();
        int values = CompactValues(grid);
        Assert.InRange(values, 20, int.MaxValue);
        var options = new ExcelSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report };
        using var output = new MemoryStream();

        if (cancel) {
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => document.SaveAsync(output, options, new CancellationToken(true)));
        } else {
            Assert.Contains("B9", Assert.ThrowsAny<Exception>(() => document.Save(output, options)).Message);
        }

        Assert.Equal(0, output.Length);
        Assert.Equal(values, CompactValues(grid));
        document.Sheets[0].Cell(12, 1).Value(1d);
        untouched.Sheets[0].Cell(12, 1).Value(1d);
        Assert.Equal(Saved(untouched), Saved(document));
    }

    [Fact]
    public void Row_definitions_keep_both_rows_that_a_file_stores_under_one_number() {
        using var package = new MemoryStream();
        byte[] sheet = Package("<row r=\"1\" hidden=\"1\"><c r=\"A1\"><v>1</v></c></row><row r=\"1\"><c r=\"B1\"><v>2</v></c></row>", string.Empty);
        package.Write(sheet, 0, sheet.Length);
        using (var sdk = SpreadsheetDocument.Open(package, true)) {
            WorksheetPart part = sdk.WorkbookPart!.WorksheetParts.Single();
            string xml;
            using (var reader = new StreamReader(part.GetStream())) xml = reader.ReadToEnd();
            using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write(xml.Replace("<sheetData>", "<sheetFormatPr defaultRowHeight=\"15\" zeroHeight=\"1\"/><sheetData>"));
        }
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(package.ToArray()));
        Assert.True(document.Sheets[0].GetOrCreateSheetData().UsesCompactRows);
        document.Sheets[0].Cell(3, 1).Value(3d);

        Assert.Equal(new[] { (1, true), (1, false), (3, false) }, document.Sheets[0].GetRowDefinitions().Select(row => (row.Index, row.Hidden)));
    }

    private static int CompactValues(ExcelWorksheetGrid grid) {
        int count = 0;
        foreach (ExcelGridRow row in grid.Rows) {
            for (int index = 0; index < row.CompactCount; index++) {
                if (!row.CompactCellAt(index).HasFormula) count++;
            }
        }
        return count;
    }

    private static ExcelDocument LoadBinarySheet(string rowAttribute, string[] rows) {
        using var package = new MemoryStream();
        byte[] sheet = Package(string.Concat(rows.Select((cells, index) => $"<row r=\"{index + 1}\"{rowAttribute}>{cells}</row>")), string.Empty);
        package.Write(sheet, 0, sheet.Length);
        using (var sdk = SpreadsheetDocument.Open(package, true)) {
            WorkbookPart workbook = sdk.WorkbookPart!;
            Write(workbook.SharedStringTablePart ?? workbook.AddNewPart<SharedStringTablePart>(),
                $"<sst xmlns=\"{Namespace}\"><si><t>plain</t></si><si><t>a_x000D_b &amp; c</t></si><si><r><t>two </t></r><r><rPr><i/></rPr><t>fonts</t></r></si><si><t>東京</t><rPh sb=\"0\" eb=\"2\"><t>トウキョウ</t></rPh></si></sst>");
            Write(workbook.WorkbookStylesPart ?? workbook.AddNewPart<WorkbookStylesPart>(),
                $"<styleSheet xmlns=\"{Namespace}\"><fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf/></cellStyleXfs><cellXfs count=\"2\"><xf/><xf numFmtId=\"2\" fontId=\"1\" applyFont=\"1\" applyNumberFormat=\"1\"/></cellXfs></styleSheet>");
        }
        return ExcelDocument.Load(new MemoryStream(package.ToArray()));

        static void Write(OpenXmlPart part, string xml) {
            using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write(xml);
        }
    }

    // The bytes of the workbook content, without the document properties that hold the time of the save.
    private static string BinaryParts(ExcelDocument document, ExcelFileFormat format) {
        using var output = new MemoryStream();
        document.Save(output, new ExcelSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
        if (format == ExcelFileFormat.Xls) {
            Assert.True(OfficeCompoundFileReader.TryRead(output.ToArray(), out OfficeCompoundFile? file, out string? error), error);
            return Convert.ToBase64String(file!.Streams["Workbook"]);
        }
        using var package = new ZipArchive(output, ZipArchiveMode.Read);
        return string.Join("\n", package.Entries.Where(entry => entry.FullName.EndsWith(".bin", StringComparison.Ordinal)).Select(entry => {
            using var content = new MemoryStream();
            using (Stream part = entry.Open()) part.CopyTo(content);
            return entry.FullName + ": " + Convert.ToBase64String(content.ToArray());
        }));
    }
}
