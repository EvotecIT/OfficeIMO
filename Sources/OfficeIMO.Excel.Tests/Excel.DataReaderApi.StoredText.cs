using System.Text.RegularExpressions;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    // The native reader and the A1Range reader take different routes through the worksheet; both return what is stored.
    [Theory]
    [InlineData(null)]
    [InlineData("A1:K2")]
    public void DataReader_GetStoredText_ReturnsWorksheetTextWithoutConversion(string? a1Range) {
        AssertStoredText(a1Range, number: "1.5", formulaResult: "2.5", scientific: "1000", secondFormulaResult: "3",
            new[] { "Name", "45352", "1.5", "1", "#N/A", "2.5", "3", "inline & text", "Name", "", "1000" });
    }

    // The streaming reader returns the value text exactly as written, even when it is not the shortest form,
    // and a formula without a cached result stores no value.
    [Fact]
    public void DataReader_GetStoredText_KeepsNumberTextAsWritten() {
        AssertStoredText(null, number: "1.50", formulaResult: "2.50", scientific: "1E3", secondFormulaResult: null,
            new[] { "Name", "45352", "1.50", "1", "#N/A", "2.50", "", "inline & text", "Name", "", "1E3" });
    }

    private static void AssertStoredText(string? a1Range, string number, string formulaResult, string scientific, string? secondFormulaResult, string[] expected) {
        byte[] package = CreateStoredTextWorkbook(out string dateStyle);
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        string worksheet = "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            + $"<worksheet xmlns=\"{main}\"><dimension ref=\"A1:K2\"/><sheetData>"
            + "<row r=\"1\">"
            + "<c r=\"A1\" t=\"s\"><v>0</v></c>"
            + $"<c r=\"B1\" s=\"{dateStyle}\"><v>45352</v></c>"
            + $"<c r=\"C1\"><v>{number}</v></c>"
            + "<c r=\"D1\" t=\"b\"><v>1</v></c>"
            + "<c r=\"E1\" t=\"e\"><v>#N/A</v></c>"
            + $"<c r=\"F1\"><f>C1+1</f><v>{formulaResult}</v></c>"
            + $"<c r=\"G1\"><f>C1*2</f>{(secondFormulaResult == null ? string.Empty : "<v>" + secondFormulaResult + "</v>")}</c>"
            + "<c r=\"H1\" t=\"inlineStr\"><is><t>inline &amp; text</t></is></c>"
            + "<c r=\"I1\" t=\"str\"><f>A1</f><v>Name</v></c>"
            + $"<c r=\"K1\"><v>{scientific}</v></c>"
            + "</row>"
            + "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>0</v></c></row>"
            + "</sheetData></worksheet>";
        package = PackageEntries.Replace(package, "xl/worksheets/sheet1.xml", worksheet);

        using var reader = ExcelDocument.OpenReader(new MemoryStream(package), new ExcelReaderOptions {
            HasHeaderRow = false,
            A1Range = a1Range
        });
        Assert.True(reader.Read());
        string[] stored = Enumerable.Range(0, reader.FieldCount).Select(reader.GetStoredText).ToArray();
        Assert.Equal(expected, stored);

        Assert.True(reader.Read());
        Assert.Equal("Name", reader.GetStoredText(0));
        Assert.Equal(string.Empty, reader.GetStoredText(10));
        Assert.Throws<IndexOutOfRangeException>(() => reader.GetStoredText(11));
        Assert.False(reader.Read());
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void DataReader_GetStoredText_ReturnsBinaryNumbersAsInvariantTextAndDatesAsSerials(ExcelFileFormat format) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(1, 2).Value(1.5);
        sheet.Cell(1, 3).Value(new DateTime(2024, 3, 1));
        sheet.Cell(1, 4).Value(true);
        sheet.Cell(1, 6).Value(7);
        byte[] package = document.ToBytes(new ExcelSaveOptions { Format = format });

        using var reader = ExcelDocument.OpenReader(new MemoryStream(package), new ExcelReaderOptions { HasHeaderRow = false });
        Assert.True(reader.Read());
        string[] stored = Enumerable.Range(0, reader.FieldCount).Select(reader.GetStoredText).ToArray();
        Assert.Equal(new[] { "Name", "1.5", "45352", "1", "", "7" }, stored);
    }

    private static byte[] CreateStoredTextWorkbook(out string dateStyle) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(1, 2).Value(new DateTime(2024, 3, 1));
        byte[] package = document.ToBytes();
        string generated = PackageEntries.ReadText(package, "xl/worksheets/sheet1.xml");
        dateStyle = Regex.Match(generated, "<c r=\"B1\" s=\"(\\d+)\"").Groups[1].Value;
        Assert.NotEqual(string.Empty, dateStyle);
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        return PackageEntries.Replace(package, "xl/sharedStrings.xml",
            $"<?xml version=\"1.0\" encoding=\"utf-8\"?><sst xmlns=\"{main}\"><si><t>Name</t></si></sst>");
    }
}
