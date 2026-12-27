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
}
