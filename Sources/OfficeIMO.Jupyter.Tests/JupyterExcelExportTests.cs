using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Jupyter.Excel;

namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterExcelExportTests {
    [Fact]
    public void SavedTableExportsSchemaOrderTypedCellsAndLiteralFormulaText() {
        using var resource = JsonDocument.Parse("""
            {
              "schema": { "fields": [{ "name": "Label" }, { "name": "Count" }, { "name": "Identifier" }, { "name": "Fraction" }, { "name": "Scientific" }] },
              "data": [{ "Identifier": 12345678901234567, "Count": -19, "Label": "=2+3", "Fraction": 0.12345678901234567, "Scientific": -1.25e-85 }]
            }
            """);
        JupyterOutput table = JupyterOutput.CreateDisplayData(new Dictionary<string, JsonElement> {
            ["application/vnd.dataresource+json"] = resource.RootElement
        });

        using var csv = new MemoryStream();
        Assert.Equal(1, table.SaveAsCsv(csv).ItemsWritten);
        string csvText = Encoding.UTF8.GetString(csv.ToArray());
        Assert.StartsWith("Label,Count,Identifier", csvText);
        Assert.Contains("'=2+3,-19,12345678901234567,0.12345678901234567,-1.25e-85", csvText);

        var options = new CsvSaveOptions { Delimiter = ';' };
        using var formatted = new MemoryStream();
        table.SaveAsCsv(formatted, options);
        Assert.Contains("'=2+3;-19;", Encoding.UTF8.GetString(formatted.ToArray()));
        Assert.Equal(CsvFormulaInjectionPolicy.Preserve, options.FormulaInjectionPolicy);

        options.FormulaInjectionPolicy = CsvFormulaInjectionPolicy.Preserve;
        using var literal = new MemoryStream();
        table.SaveAsCsv(literal, options);
        Assert.Contains("\n=2+3;-19;", Encoding.UTF8.GetString(literal.ToArray()));

        using var reused = new MemoryStream(new byte[csv.Length + 99]);
        reused.Position = 5;
        table.SaveAsCsv(reused);
        Assert.Equal(0, reused.Position);
        Assert.Equal(csv.ToArray(), reused.ToArray());
        var invalid = new CsvSaveOptions { FormulaInjectionPolicy = (CsvFormulaInjectionPolicy)999 };
        Assert.Throws<ArgumentOutOfRangeException>(() => table.SaveAsCsv(reused, invalid));
        Assert.Equal(csv.ToArray(), reused.ToArray());

        using var destination = new MemoryStream();
        Assert.Equal(1, table.SaveAsExcel(destination).ItemsWritten);
        destination.Position = 0;
        using ExcelDocument workbook = ExcelDocument.Load(destination);
        ExcelSheet sheet = workbook["Notebook data"];
        Assert.Equal("Label", sheet.Cell(1, 1).GetValue<string>());
        Assert.Equal("=2+3", Assert.IsType<string>(sheet.Cell(2, 1).GetValue().Value));
        Assert.Equal(-19, sheet.Cell(2, 2).GetValue<int>());
        Assert.Equal("12345678901234567", Assert.IsType<string>(sheet.Cell(2, 3).GetValue().Value));
        Assert.Equal("0.12345678901234567", Assert.IsType<string>(sheet.Cell(2, 4).GetValue().Value));
        Assert.Equal(-1.25e-85, sheet.Cell(2, 5).GetValue<double>());

        string directory = Path.Combine(Path.GetTempPath(), "officeimo-notebook-table-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string csvPath = Path.Combine(directory, "table.csv");
            Assert.Equal(csvPath, table.SaveAsCsv(csvPath).OutputPath);
            Assert.Equal(csv.ToArray(), File.ReadAllBytes(csvPath));
            Assert.Throws<IOException>(() => table.SaveAsCsv(csvPath, new CsvSaveOptions { Delimiter = ';', FileConflict = OfficeFileConflictPolicy.Fail }));
            Assert.Equal(csv.ToArray(), File.ReadAllBytes(csvPath));
            var append = new CsvSaveOptions { Append = true };
            table.SaveAsCsv(csvPath, append);
            Assert.True(append.IncludeHeaderRow);
            Assert.Equal(csvText + csvText.Substring(csvText.IndexOf('\n') + 1), File.ReadAllText(csvPath));
            // A preamble is not a record. The first append must still include the header.
            File.WriteAllBytes(csvPath, Encoding.UTF8.GetPreamble());
            append.Encoding = Encoding.UTF8;
            table.SaveAsCsv(csvPath, append);
            Assert.Equal(Encoding.UTF8.GetPreamble().Concat(csv.ToArray()).ToArray(), File.ReadAllBytes(csvPath));
            string compressed = csvPath + ".gz";
            table.SaveAsCsv(compressed);
            using (var input = File.OpenRead(compressed))
            using (var gzip = new System.IO.Compression.GZipStream(input, System.IO.Compression.CompressionMode.Decompress))
            using (var decoded = new StreamReader(gzip)) {
                Assert.Equal(csvText, decoded.ReadToEnd());
            }
            string excelPath = Path.Combine(directory, "table.xlsx");
            Assert.Equal(excelPath, table.SaveAsExcel(excelPath).OutputPath);
            using ExcelDocument reopened = ExcelDocument.Load(excelPath);
            Assert.Equal("=2+3", Assert.IsType<string>(reopened["Notebook data"].Cell(2, 1).GetValue().Value));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }
}
