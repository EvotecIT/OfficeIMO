using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.Tests;

public sealed class OfficeConverterCultureTests {
    [Fact]
    public async Task SharedCultureFillsInWhereTheFormatSetsNone() {
        byte[] workbook = Workbook();
        var options = new OfficeConversionOptions { Culture = CultureInfo.GetCultureInfo("de-DE") };
        Assert.Contains("1234,5", await PdfText(workbook, options));
        Assert.Null(options.ExcelPdf);

        options.ExcelPdf = new() { Culture = CultureInfo.InvariantCulture };
        Assert.Contains("1234.5", await PdfText(workbook, options));
    }

    [Theory]
    [InlineData(".docx", ".pdf")]
    [InlineData(".xlsx", ".xls")]
    public async Task RoutesThatFormatNothingRefuseACulture(string source, string target) {
        using var input = new MemoryStream(source == ".docx" ? Document() : Workbook());
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<ArgumentException>(() => OfficeConverter.ConvertAsync(input,
            source == ".docx" ? OfficeDocumentFormat.Word : OfficeDocumentFormat.Excel, output,
            target == ".pdf" ? OfficeDocumentFormat.Pdf : OfficeDocumentFormat.Excel, new OfficeConversionOptions {
                SourceName = "source" + source, TargetName = "target" + target, Culture = CultureInfo.GetCultureInfo("de-DE")
            }));
        Assert.Equal("Culture", error.ParamName);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task CsvNumbersAreReadAndWrittenWithTheSharedCulture() {
        var options = new OfficeConversionOptions { Culture = CultureInfo.GetCultureInfo("de-DE"), SourceName = "in.json", TargetName = "out.csv" };
        Assert.Contains("1234,5", await Data("[{\"amount\":1234.5}]", OfficeDocumentFormat.Json, OfficeDocumentFormat.Csv, options));

        options.SourceName = "in.tsv"; options.TargetName = "out.json";
        Assert.Contains("1234.5", await Data("amount\n1234,5\n", OfficeDocumentFormat.Csv, OfficeDocumentFormat.Json, options));

        options.Data = new() { CsvReader = new() { Culture = CultureInfo.GetCultureInfo("en-US"), Delimiter = ';' } };
        options.SourceName = "in.csv";
        Assert.Contains("1234.5", await Data("amount\n1234.5\n", OfficeDocumentFormat.Csv, OfficeDocumentFormat.Json, options));
    }

    [Fact]
    public async Task SavedMixedBatchKeepsTheCultureForTheRoutesThatUseIt() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-culture-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string workbook = Path.Combine(root, "budget.xlsx"), document = Path.Combine(root, "letter.docx"), job = Path.Combine(root, "job.json");
            File.WriteAllBytes(workbook, Workbook());
            File.WriteAllBytes(document, Document());
            var batch = new OfficeBatchOptions {
                InputPaths = [workbook, document], OutputDirectory = Path.Combine(root, "pdf"), ResumeFrom = Path.Combine(root, "state", "plan.json"),
                ConversionOptions = new() { Culture = CultureInfo.GetCultureInfo("de-DE") }
            };
            batch.Save(job);

            OfficeBatchReport report = await OfficeConverter.ConvertBatchAsync(OfficeBatchOptions.Load(job));
            Assert.Equal(2, report.Summary.Completed);
            using (var pdf = PdfDocument.Load(report.Items.Single(item => item.InputPath == workbook).OutputPath!)) Assert.Contains("1234,5", pdf.Read().Text, StringComparison.Ordinal);

            Assert.True((await OfficeConverter.ConvertBatchAsync(OfficeBatchOptions.Load(job))).Succeeded);
            batch.ConversionOptions.Culture = CultureInfo.GetCultureInfo("fr-FR");
            Assert.False((await OfficeConverter.ConvertBatchAsync(batch)).Succeeded);

            var changed = (CultureInfo)CultureInfo.GetCultureInfo("de-DE").Clone();
            changed.NumberFormat.NumberDecimalSeparator = "'";
            batch.ConversionOptions.Culture = changed;
            Assert.Throws<NotSupportedException>(() => batch.ToJson(root));
        } finally { Directory.Delete(root, true); }
    }

    private static byte[] Workbook() {
        using var workbook = ExcelDocument.Create();
        workbook.AddSheet("Data").Cell(1, 1).Value(1234.5);
        return workbook.ToBytes();
    }

    private static byte[] Document() {
        using var document = WordDocument.Create();
        document.AddParagraph("Stored text");
        return document.ToBytes();
    }

    private static async Task<string> PdfText(byte[] source, OfficeConversionOptions options) {
        using var input = new MemoryStream(source);
        using var output = new MemoryStream();
        await OfficeConverter.ConvertAsync(input, OfficeDocumentFormat.Excel, output, OfficeDocumentFormat.Pdf, options);
        output.Position = 0;
        using var pdf = PdfDocument.Load(output);
        return pdf.Read().Text;
    }

    private static async Task<string> Data(string source, OfficeDocumentFormat from, OfficeDocumentFormat to, OfficeConversionOptions options) {
        using var input = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(source));
        using var output = new MemoryStream();
        await OfficeConverter.ConvertAsync(input, from, output, to, options);
        return System.Text.Encoding.UTF8.GetString(output.ToArray());
    }
}
