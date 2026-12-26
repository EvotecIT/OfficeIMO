using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Record layouts that Excel writes to .xlsb worksheets and this library doesn't.</summary>
public sealed class ExcelXlsbSourceRecordLayoutsTests {
    private const string Worksheet = "xl/worksheets/sheet1.bin";

    [Fact]
    public void A_shared_formula_range_can_contain_an_array_formula() {
        byte[] workbook = CreateSharedFormulaAroundArray();
        using ExcelDocument document = Load(workbook);
        AssertFormulas(document, "A2+5");

        // Changing one shared cell writes the others with formulas of their own.
        document["Data"].Cell(2, 2).Formula("A2+6");
        using ExcelDocument saved = Load(document.ToBytes(ExcelFileFormat.Xlsb));
        AssertFormulas(saved, "A2+6");
        Assert.Equal(new[] { 426 }, GroupTypes(document.ToBytes(ExcelFileFormat.Xlsb)));

        // Editing another cell keeps both groups.
        using ExcelDocument untouched = Load(workbook);
        untouched["Data"].Cell(6, 1).Value("new");
        Assert.Equal(new[] { 427, 426 }, GroupTypes(untouched.ToBytes(ExcelFileFormat.Xlsb)));

        // A cell that names no group has no formula, whether one range covers it, as in B4, or two.
        uint row = 0;
        using ExcelDocument damaged = Load(Rewrite(workbook, (record, write) => {
            if (record.Type == 0) row = XlsbFormulaGroup.Read(record.Data, 0);
            if (record.Type == 9 && row >= 2) XlsbFormulaGroup.Put(record.Data, 23, 8);
            write(record.Type, record.Data);
        }));
        Assert.Equal(new[] { "A1+5", "A2+5", null, null }, Enumerable.Range(1, 4).Select(line => damaged["Data"].GetFormulaText(line, 2)));

        static void AssertFormulas(ExcelDocument document, string second) {
            ExcelSheet sheet = document["Data"];
            Assert.Equal(new[] { "A1+5", second, "SUM(A1:A2)", "A4+5" }, Enumerable.Range(1, 4).Select(row => sheet.GetFormulaText(row, 2)));
        }
    }

    [Fact]
    public void Array_formula_ranges_that_overlap_are_rejected() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.SetArrayFormula("B1:B2", "A1:A2*2");
        sheet.SetArrayFormula("B3:B4", "A3:A4*2");
        byte[] damaged = Rewrite(source.ToBytes(ExcelFileFormat.Xlsb), (record, write) => {
            if (record.Type == 426) XlsbFormulaGroup.Put(record.Data, 4, 3); // The last row of either range.
            write(record.Type, record.Data);
        });
        Assert.Throws<OfficeInvalidFileException>(() => Load(damaged));
    }

    [Fact]
    public void A_cell_record_inside_a_future_record_block_is_not_part_of_the_cell_table() {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data").Cell(1, 1).Value("Name");
        source["Data"].Cell(2, 1).Value("First");
        byte[] blank = { 0, 0, 0, 0, 8, 0, 0, 0, 0 };
        byte[] AddBlocks(bool terminated = true, bool sheetData = false) => Rewrite(source.ToBytes(ExcelFileFormat.Xlsb), (record, write) => {
            if (record.Type is 145 or 130) { // BrtBeginSheetData and BrtEndSheet
                write(XlsbFutureRecord.BrtFRTBegin, new byte[] { 2, 14, 1, 0 });
                if (sheetData) write(145, Array.Empty<byte>());
                write(1, blank);
                if (sheetData) write(146, Array.Empty<byte>());
                if (terminated || record.Type == 145) write(XlsbFutureRecord.BrtFRTEnd, Array.Empty<byte>());
            }
            write(record.Type, record.Data);
        });
        byte[] workbook = AddBlocks(), unterminated = AddBlocks(terminated: false);
        Assert.Throws<OfficeInvalidFileException>(() => Load(unterminated));
        Assert.Throws<InvalidDataException>(() => {
            using var rows = ExcelDocument.OpenReader(new MemoryStream(unterminated));
            while (rows.Read()) { }
        });

        foreach (byte[] content in new[] { workbook, AddBlocks(sheetData: true) }) {
            using var rows = ExcelDocument.OpenReader(new MemoryStream(content));
            Assert.True(rows.Read());
            Assert.Equal("First", rows.GetValue(0));
            Assert.False(rows.Read());
        }
        using ExcelDocument document = Load(workbook);
        document["Data"].Cell(3, 1).Value("Second");
        byte[] saved = document.ToBytes(ExcelFileFormat.Xlsb);
        Assert.Contains(Records(saved), record => record.Type == 1 && record.Data.SequenceEqual(blank));
        using ExcelDocument reloaded = Load(saved);
        Assert.Equal(new[] { "Name", "First", "Second" }, Enumerable.Range(1, 3).Select(row => reloaded["Data"].Cell(row, 1).GetValue<string>()));
    }

    /// <summary>B1, B2 and B4 share a formula whose range, B1:B4, also covers the array formula in B3.</summary>
    private static byte[] CreateSharedFormulaAroundArray() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        for (int row = 1; row <= 4; row++) {
            sheet.Cell(row, 1).Value(row * 10D);
            if (row != 3) sheet.Cell(row, 2).Formula("A" + row + "+5");
        }
        sheet.SetArrayFormula("B3:B3", "SUM(A1:A2)");
        sheet.Calculate();
        uint current = 0;
        return Rewrite(source.ToBytes(ExcelFileFormat.Xlsb), (record, write) => {
            if (record.Type == 0) current = XlsbFormulaGroup.Read(record.Data, 0);
            if (record.Type != 9 || current == 2) {
                write(record.Type, record.Data);
                return;
            }
            // PtgExp names the first cell: its row in the token, its column in the extra data.
            byte[] cell = new byte[35];
            Buffer.BlockCopy(record.Data, 0, cell, 0, 16);
            XlsbFormulaGroup.Put(cell, 18, 5);
            cell[22] = 1;
            XlsbFormulaGroup.Put(cell, 27, 4);
            XlsbFormulaGroup.Put(cell, 31, 1);
            write(9, cell);
            if (current != 0) return;
            byte[] shared = new byte[35];
            XlsbFormulaGroup.Put(shared, 4, 3);
            XlsbFormulaGroup.Put(shared, 8, 1);
            XlsbFormulaGroup.Put(shared, 12, 1);
            XlsbFormulaGroup.Put(shared, 16, 11);
            // The cell to the left in the same row, 5, add.
            new byte[] { 0x4c, 0, 0, 0, 0, 0xff, 0xff, 0x1e, 5, 0, 0x03 }.CopyTo(shared, 20);
            write(427, shared);
        });
    }

    private static int[] GroupTypes(byte[] workbook) => Records(workbook).Select(static record => record.Type).Where(static type => type is 426 or 427).ToArray();

    private static byte[] Rewrite(byte[] workbook, Action<XlsbRecord, Action<int, byte[]>> rewrite) {
        using var output = new MemoryStream();
        foreach (XlsbRecord record in Records(workbook)) rewrite(record, (type, payload) => XlsbRecordWriter.Write(output, type, payload));
        return PackageEntries.Replace(workbook, Worksheet, output.ToArray());
    }

    private static IReadOnlyList<XlsbRecord> Records(byte[] workbook) {
        using var input = new MemoryStream(PackageEntries.ReadBytes(workbook, Worksheet), writable: false);
        return XlsbRecordReader.ReadAll(input);
    }

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));
}
