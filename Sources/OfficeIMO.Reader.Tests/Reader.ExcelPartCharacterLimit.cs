using System.IO.Compression;
using System.Text.Json;
using System.Xml;
using OfficeIMO.Excel;
using OfficeIMO.Reader.Excel;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderExcelPartCharacterLimitTests {
    /// <summary>A limit no part can reach reads the stored worksheet; one that may apply reads the loaded cells.</summary>
    [Fact]
    public void ThePartLimitNeverChangesTheDocumentAndStillRejectsALongerWorksheet() {
        byte[] workbook = AddUnusedPart(CreateWorkbook(), 200_000);

        string unreachable = Read(workbook, 1_000_000);
        string reachable = Read(workbook, 100_000);

        Assert.Contains("https://example.test/row", unreachable, StringComparison.Ordinal);
        Assert.Contains("Checked by hand", unreachable, StringComparison.Ordinal);
        Assert.Equal(unreachable, reachable);
        Assert.Throws<XmlException>(() => Read(workbook, 5_000));
    }

    /// <summary>The ZIP directory decides which limit can apply, so a size it understates must not let the part through.</summary>
    [Fact]
    public void AWorksheetLongerThanItsDeclaredSizeIsRejectedInsteadOfReadPastTheLimit() {
        byte[] workbook = CreateWorkbook();
        DeclareSize(workbook, "xl/worksheets/sheet1.xml", 1_000);

        Assert.Throws<InvalidDataException>(() => Read(workbook, 5_000));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("Trend")]
    public void AChartLongerThanTheLimitIsRejected(string? chartSheet) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Orders");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(5);
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2",
            new ExcelChartOptions { ChartSheetName = chartSheet, Title = new string('x', 50_000) });

        Assert.Throws<XmlException>(() => Read(document.ToBytes(), 40_000));
    }

    [Fact]
    public void ARowPastTheLastWorksheetRowIsLeftOut() {
        byte[] workbook = ReplaceWorksheet(CreateWorkbook(), "<row r=\"5\"><c r=\"A5\"><v>7</v></c></row><row r=\"6\"><c r=\"A6\"><v>9</v></c></row>"
            + "<row r=\"1048577\"><c r=\"A1048577\"><v>8</v></c></row>");

        Assert.Contains("A5:A6", Read(workbook, 1_000_000), StringComparison.Ordinal);
    }

    private static string Read(byte[] workbook, long limit) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler().Build();
        return JsonSerializer.Serialize(reader.ReadDocument(workbook, "source.xlsx", new ReaderOptions {
            OpenXmlMaxCharactersInPart = limit,
            Inspection = new ReaderInspectionOptions()
        }));
    }

    // Rows with nothing but values sit beside rows with a formula, a link, a comment and a table.
    private static byte[] CreateWorkbook() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 200; row++) {
            sheet.Cell(row, 1).Value(row);
            sheet.Cell(row, 2).Value("Text " + row);
        }
        sheet.Cell(50, 3).Formula("A50*2");
        sheet.SetHyperlink(60, 3, "https://example.test/row", display: "Row");
        sheet.AddComment(70, 2, "Checked by hand");
        sheet.Cell(1, 5).Value("Name");
        sheet.Cell(1, 6).Value("Amount");
        sheet.Cell(2, 5).Value("First");
        sheet.Cell(2, 6).Value(12.5);
        sheet.AddTable("E1:F2", name: "Amounts");
        return document.ToBytes();
    }

    private static byte[] AddUnusedPart(byte[] workbook, int length) {
        using var stream = new MemoryStream();
        stream.Write(workbook, 0, workbook.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            using var writer = new StreamWriter(archive.CreateEntry("custom/unused.xml").Open());
            writer.Write("<unused>" + new string('x', length) + "</unused>");
        }
        return stream.ToArray();
    }

    private static byte[] ReplaceWorksheet(byte[] workbook, string rows) {
        const string name = "xl/worksheets/sheet1.xml";
        using var stream = new MemoryStream();
        stream.Write(workbook, 0, workbook.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            archive.GetEntry(name)!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open());
            writer.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" + rows + "</sheetData></worksheet>");
        }
        return stream.ToArray();
    }

    // Changes the uncompressed size in both headers of one entry, so that only its content disagrees.
    private static void DeclareSize(byte[] package, string name, int size) {
        for (int offset = 0; offset <= package.Length - 46; offset++) {
            if (BitConverter.ToUInt32(package, offset) != 0x02014B50U) continue;
            int nameLength = BitConverter.ToUInt16(package, offset + 28);
            if (System.Text.Encoding.ASCII.GetString(package, offset + 46, nameLength) != name) continue;
            BitConverter.GetBytes(size).CopyTo(package, offset + 24);
            BitConverter.GetBytes(size).CopyTo(package, BitConverter.ToInt32(package, offset + 42) + 22);
            return;
        }
        throw new InvalidOperationException("The worksheet entry was not found.");
    }
}
