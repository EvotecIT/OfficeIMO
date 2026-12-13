using System.Text.Json;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ReportExportTests : IDisposable {
    private readonly DirectoryInfo _root = Directory.CreateTempSubdirectory();
    private static string Definition => Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc");
    private string Bindings => Path.Combine(_root.FullName, "data.json");
    private string Output => Path.Combine(_root.FullName, "report.pdf");
    public void Dispose() => _root.Delete(recursive: true);

    [Fact]
    public async Task CliExportsLocalRowsWithTheReportsCulture() {
        string localized = Path.Combine(_root.FullName, "sales.rdl");
        File.WriteAllText(localized, File.ReadAllText(Definition).Replace("</Report>", "<Language>pl-PL</Language></Report>", StringComparison.Ordinal));
        File.WriteAllText(Bindings, """{"datasets":{"Sales":[{"Region":"North","Amount":7.5}]}}""");
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int code = await OfficeImoToolApp.RunAsync(["report", "export", localized, Output, "--data", Bindings], Stream.Null, output, error);
        Assert.True(code == 0, error.ToString());
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Equal(1, json.RootElement.GetProperty("pageCount").GetInt32());
        using var stream = File.OpenRead(Output);
        using var pdf = PdfDocument.Load(stream);
        Assert.Contains("7,5", pdf.ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true, 6)]
    [InlineData(false, 4)]
    public async Task CliReportsWriteAndBindingFailuresWithoutReplacingFiles(bool valid, int expected) {
        File.WriteAllText(Bindings, valid ? """{"datasets":{"Sales":[{"Region":"North","Amount":1}]}}""" : "{");
        File.WriteAllText(Output, "original");
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int code = await OfficeImoToolApp.RunAsync(["report", "export", Definition, Output, "--data", Bindings], Stream.Null, output, error);
        Assert.Equal(expected, code);
        Assert.Equal(0, output.Length);
        Assert.NotEmpty(error.ToString());
        Assert.Equal("original", File.ReadAllText(Output));
    }

    [Theory]
    [InlineData("""{"Region":"North","Amount":1e-29}""")]
    [InlineData("""{"Region":"North","Amount":9999999999999999999999999999.99}""")]
    [InlineData("""{"Region":"North","Amount":1,"Amount":2}""")]
    [InlineData("""{"Region":"North"}""")]
    [InlineData("""{"Region":"North","Amount":1,"Extra":2}""")]
    public async Task InvalidOrInexactRowsLeaveNoOutput(string row) {
        File.WriteAllText(Bindings, "{\"datasets\":{\"Sales\":[" + row + "]}}");
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficeReportExport.ExportAsync(Definition, Output, new OfficeReportExportOptions { DataPath = Bindings }));
        Assert.False(File.Exists(Output));
    }

    [Fact]
    public async Task RevokingPublicationAfterRenderingRemovesTheStagedFile() {
        File.WriteAllText(Bindings, """{"datasets":{"Sales":[{"Region":"East","Amount":42}]}}""");
        await Assert.ThrowsAsync<IOException>(() =>
            OfficeReportExport.ExportAsync(Definition, Output,
                new OfficeReportExportOptions { DataPath = Bindings, PublicationGuard = new Revoked() }));
        Assert.Equal(Bindings, Assert.Single(Directory.GetFiles(_root.FullName)));
    }

    [Theory]
    [InlineData("report.xlsx")]
    [InlineData("report.docx")]
    [InlineData("report.html")]
    [InlineData("report.rtf")]
    [InlineData("report.csv")]
    [InlineData("report.json")]
    [InlineData("report.xml")]
    public async Task TheDestinationExtensionSelectsTheFormat(string name) {
        File.WriteAllText(Bindings, """[{"Region":"North","Amount":7.5}]""");
        string path = Path.Combine(_root.FullName, name);
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int code = await OfficeImoToolApp.RunAsync(["report", "export", Definition, path, "--data", Bindings], Stream.Null, output, error);
        Assert.True(code == 0, error.ToString());
        Assert.True(new FileInfo(path).Length > 0);
        Assert.Equal(6, await OfficeImoToolApp.RunAsync(["report", "export", Definition, path, "--data", Bindings], Stream.Null, output, error));
        Assert.Equal(0, await OfficeImoToolApp.RunAsync(["report", "export", Definition, path, "--data", Bindings, "--force"], Stream.Null, output, error));
    }

    [Fact]
    public async Task CallerRowsNeedEveryFieldAndKeyFilesNeverShowTheirContent() {
        var row = new Dictionary<string, object?> { ["Region"] = "North", ["Amount"] = 7.5m };
        var options = Rows(row);
        Assert.Equal(7.5m, OfficeReportExport.Load(Definition, options).ToDataTable().Rows[0]["Amount"]);
        row.Remove("Region");
        Assert.Contains("Region", Assert.Throws<InvalidDataException>(() => OfficeReportExport.Load(Definition, options)).Message, StringComparison.Ordinal);

        string report = Path.Combine(_root.FullName, "sales.rpt"), key = Path.Combine(_root.FullName, "key.txt");
        File.WriteAllText(report, "not a report");
        File.WriteAllText(key, "not-the-expected-shape");
        using var output = new MemoryStream();
        using var error = new StringWriter();
        Assert.Equal(4, await OfficeImoToolApp.RunAsync(["report", "inspect", report, "--format-key-file", key], Stream.Null, output, error));
        Assert.DoesNotContain("expected-shape", error.ToString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Float", "1.5", "1.5")]
    [InlineData("Float", "-2e1", "-20")]
    [InlineData("Float", "1,5", null)]
    [InlineData("DateTime", "2026-01-01T23:30:00+00:00", "2026-01-01 23:30")]
    [InlineData("DateTime", "2026-01-01T23:30:00-11:00", "2026-01-01 23:30")]
    [InlineData("DateTime", "2026-01-01T23:30:00", "2026-01-01 23:30")]
    public void TextValuesKeepTheirDecimalPointAndClockTime(string type, string value, string? expected) {
        string report = Path.Combine(_root.FullName, "typed.rdl");
        string format = type == "Float" ? "0.##" : "yyyy-MM-dd HH:mm";
        File.WriteAllText(report, File.ReadAllText(Definition).Replace("</Report>",
                "<ReportParameters><ReportParameter Name=\"Value\"><DataType>" + type + "</DataType></ReportParameter></ReportParameters></Report>",
                StringComparison.Ordinal)
            .Replace("Regional sales", "=Format(Parameters!Value.Value, \"" + format + "\")", StringComparison.Ordinal));
        var text = Rows();
        text.Parameters = new Dictionary<string, object?> { ["Value"] = value };
        if (expected == null) {
            Assert.Throws<InvalidDataException>(() => OfficeReportExport.Load(report, text));
            return;
        }
        File.WriteAllText(Bindings, "{\"datasets\":{\"Sales\":[]},\"parameters\":{\"Value\":" + (type == "Float" ? expected : "\"" + value + "\"") + "}}");
        foreach (var options in new[] { text, new OfficeReportExportOptions { DataPath = Bindings } }) {
            using var stream = new MemoryStream();
            OfficeIMO.Reporting.Html.ReportHtmlExtensions.SaveAsHtml(OfficeReportExport.Load(report, options), stream);
            Assert.Contains(expected, System.Text.Encoding.UTF8.GetString(stream.ToArray()), StringComparison.Ordinal);
        }
    }

    [Fact]
    public async Task AnExportNeverReplacesItsOwnDataFile() {
        File.WriteAllText(Bindings, "[]");
        await Assert.ThrowsAsync<ArgumentException>(() => OfficeReportExport.ExportAsync(Definition, Bindings,
            new OfficeReportExportOptions { DataPath = Bindings, FileConflict = OfficeFileConflictPolicy.Replace }));
        using var output = new MemoryStream();
        using var error = new StringWriter();
        Assert.NotEqual(0, await OfficeImoToolApp.RunAsync(["report", "export", Definition, Bindings, "--data", Bindings, "--force"], Stream.Null, output, error));
        Assert.Equal("[]", File.ReadAllText(Bindings));
    }

    private static OfficeReportExportOptions Rows(params Dictionary<string, object?>[] rows) => new() {
        Data = new Dictionary<string, IEnumerable<IReadOnlyDictionary<string, object?>>> { [""] = rows }
    };

    private sealed class Revoked : IOfficePublicationGuard {
        private int _calls;
        public Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken cancellationToken) =>
            Task.FromResult(++_calls == 1);
    }
}
