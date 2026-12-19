using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Data.Conversions.Tests;

// Worksheets are the typed table target: rows round-trip through a workbook, and what a cell cannot hold is reported.
public class ExcelConversionTests {
    [Fact]
    public void JsonRowsRoundTripThroughAWorkbook() {
        JsonNode rows = JsonNode.Parse("""
            {"people":[{"id":1,"name":"Ann","score":1.5,"active":true,"address":{"city":"Gdansk"}},{"id":2,"name":"Bob","score":2,"active":false,"address":{"city":"Warsaw"}}],
             "teams":[{"team":"Red"}]}
            """)!;
        using var workbook = new MemoryStream();
        OfficeConversionReport written = rows.SaveAsExcel(workbook);
        Assert.False(written.HasLoss);
        workbook.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(workbook);
        Assert.Equal(new[] { "people", "teams" }, document.Sheets.Select(s => s.Name).ToArray());
        JsonNode back = document.ToJson()!;
        Assert.Equal("Gdansk", back["people"]![0]!["address"]!["city"]!.GetValue<string>());
        Assert.Equal(1.5m, back["people"]![0]!["score"]!.GetValue<decimal>());
        Assert.False(back["people"]![1]!["active"]!.GetValue<bool>());
        Assert.Equal("Red", back["teams"]![0]!["team"]!.GetValue<string>());
    }

    [Fact]
    public void LongNumbersAndOffsetsAreReported() {
        JsonNode rows = JsonNode.Parse("[{\"id\":12345678901234567,\"at\":\"2026-11-10T10:00:00+01:00\"}]")!;
        using var workbook = new MemoryStream();
        OfficeConversionReport report = rows.SaveAsExcel(workbook);
        Assert.Contains(OfficeDiagnosticCodes.NumberPrecision, report.Diagnostics.Select(d => d.Code));
        workbook.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(workbook);
        Assert.Equal("12345678901234567", document.ToJson()![0]!["id"]!.GetValue<string>());
    }

    [Fact]
    public void TruncatedSheetNamesKeepSurrogatePairsWhole() {
        string truncated = new string('a', 30) + "\U0001F600";
        string collision = new string('b', 26) + "\U0001F600" + "ccc";
        var rows = new JsonObject {
            [truncated] = new JsonArray(new JsonObject { ["x"] = 1 }),
            [collision] = new JsonArray(new JsonObject { ["x"] = 2 }),
            [collision + "d"] = new JsonArray(new JsonObject { ["x"] = 3 })
        };
        using var workbook = new MemoryStream();
        rows.SaveAsExcel(workbook);
        workbook.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(workbook);

        Assert.Equal(new[] { new string('a', 30), collision, new string('b', 26) + " (2)" },
            document.Sheets.Select(sheet => sheet.Name).ToArray());
    }

    [Fact]
    public void WorksheetRowsRoundTripThroughXmlIntoAnExistingSheetAtAPosition() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet data = source.AddSheet("Data");
        data.Cell(2, 3).Value("Code"); data.Cell(2, 4).Value("Note"); data.Cell(2, 5).Value("City");
        data.Cell(3, 3).Value("00127"); data.Cell(3, 4).Value("=SUM(A1)"); data.Cell(3, 5).Value("\u0141\u00f3d\u017a & <data>");
        data.Cell(4, 3).Value("00002"); data.Cell(4, 4).Value("Ready");
        var xml = data.ToXml(new DataConversionOptions { Range = "C2:E4" });

        using ExcelDocument target = ExcelDocument.Create();
        ExcelSheet sheet = target.AddSheet("Import");
        sheet.Cell(1, 1).Value("Keep");
        OfficeConversionReport report = sheet.ImportData(xml, startRow: 5, startColumn: 2, new DataConversionOptions { Select = "root.item" });

        Assert.Equal(("XML", "Excel", 2L), (report.Source, report.Target, report.ItemsWritten));
        Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());
        Assert.Equal(new[] { "Code", "Note", "City" }, new[] { 2, 3, 4 }.Select(c => sheet.Cell(5, c).GetValue<string>()).ToArray());
        Assert.Equal("00127", sheet.Cell(6, 2).GetValue<string>());
        Assert.Null(sheet.GetFormulaText(6, 3));
        Assert.Null(sheet.Cell(7, 4).GetValue<string>());

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(target.ToBytes()));
        ExcelSheet saved = reopened.Sheets[0];
        Assert.Equal("=SUM(A1)", saved.Cell(6, 3).GetValue<string>());
        Assert.Null(saved.GetFormulaText(6, 3));
        Assert.Equal("\u0141\u00f3d\u017a & <data>", saved.Cell(6, 4).GetValue<string>());
        Assert.Equal("Ready", saved.Cell(7, 3).GetValue<string>());
    }

    [Fact]
    public void ImportedDataIsConvertedBeforeTheWorksheetChanges() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Keep");
        byte[] json = Encoding.UTF8.GetBytes("[{\"id\":12345678901234567}]");

        Assert.Throws<OfficeConversionException>(() =>
            sheet.ImportData(new MemoryStream(json), DataFormat.Json, options: new DataConversionOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Throws<ArgumentException>(() => sheet.ImportData(new MemoryStream(json), DataFormat.Xlsx));
        byte[] overlong = Encoding.UTF8.GetBytes("[{\"id\":\"a\"},{\"id\":\"" + new string('x', 32_768) + "\"}]");
        Assert.Throws<OfficeConversionException>(() => sheet.ImportData(new MemoryStream(overlong), DataFormat.Json));
        Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());

        OfficeConversionReport report = sheet.ImportData(new MemoryStream(json), DataFormat.Json, startRow: 3);
        Assert.Contains(OfficeDiagnosticCodes.NumberPrecision, report.Diagnostics.Select(d => d.Code));
        Assert.Equal("id", sheet.Cell(3, 1).GetValue<string>());
        Assert.Equal("12345678901234567", sheet.Cell(4, 1).GetValue<string>());
    }

    [Theory]
    [InlineData(DataFormat.Csv, "id,name\n007,Ann\n")]
    [InlineData(DataFormat.Tsv, "id\tname\n007\tAnn\n")]
    public void DelimitedDataIsImportedAtThePositionWithoutATable(DataFormat format, string text) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");

        OfficeConversionReport report = sheet.ImportData(new MemoryStream(Encoding.UTF8.GetBytes(text)), format, startRow: 2, startColumn: 3,
            new DataConversionOptions { InferTypes = false });

        Assert.Equal(1, report.ItemsWritten);
        Assert.Equal("id", sheet.Cell(2, 3).GetValue<string>());
        Assert.Equal("007", sheet.Cell(3, 3).GetValue<string>());
        Assert.Equal("Ann", sheet.Cell(3, 4).GetValue<string>());
        Assert.Empty(sheet.GetTables());
    }

    [Fact]
    public void WorksheetStreamSavesMatchPathSavesAndObserveCancellation() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("People");
        sheet.Cell(1, 1).Value("name");
        sheet.Cell(2, 1).Value("Ann");
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-stream-saves-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            foreach ((string extension, Action<string> savePath, Action<Stream, CancellationToken> saveStream) in new (string, Action<string>, Action<Stream, CancellationToken>)[] {
                ("xml", path => sheet.SaveAsXml(path), (stream, token) => sheet.SaveAsXml(stream, cancellationToken: token)),
                ("yaml", path => sheet.SaveAsYaml(path), (stream, token) => sheet.SaveAsYaml(stream, cancellationToken: token))
            }) {
                string path = Path.Combine(folder, "people." + extension);
                savePath(path);
                using var stream = new MemoryStream();
                saveStream(stream, CancellationToken.None);
                Assert.Equal(File.ReadAllBytes(path), stream.ToArray());

                using var cancelled = new MemoryStream();
                Assert.ThrowsAny<OperationCanceledException>(() => saveStream(cancelled, new CancellationToken(canceled: true)));
                Assert.Equal(0, cancelled.Length);
            }
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Theory]
    [InlineData(DataFormat.Csv, "id,count\n007,12\n")]
    [InlineData(DataFormat.Tsv, "id\tcount\n007\t12\n")]
    public void DelimitedDataKeepsNonCanonicalNumbersAsTextWhenTypesAreInferred(DataFormat format, string text) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");

        sheet.ImportData(new MemoryStream(Encoding.UTF8.GetBytes(text)), format);

        Assert.Equal("007", Assert.IsType<string>(sheet.Cell(2, 1).GetValue().Value));
        Assert.Equal(12, sheet.Cell(2, 2).GetValue<int>());
    }

    [Fact]
    public void LiteralDelimitedImportsApplyColumnSelectionAndLimits() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        byte[] csv = Encoding.UTF8.GetBytes("a,b\n1,2\n");

        sheet.ImportData(new MemoryStream(csv), DataFormat.Csv, options: new DataConversionOptions { InferTypes = false, Columns = new[] { "b" } });
        Assert.Equal("b", sheet.Cell(1, 1).GetValue<string>());
        Assert.Equal("2", sheet.Cell(2, 1).GetValue<string>());
        Assert.Null(sheet.Cell(1, 2).GetValue().Value);

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => sheet.ImportData(new MemoryStream(csv), DataFormat.Csv, startRow: 5,
            options: new DataConversionOptions { InferTypes = false, MaxColumns = 1 }));
        Assert.Null(sheet.Cell(5, 1).GetValue().Value);
    }
}
