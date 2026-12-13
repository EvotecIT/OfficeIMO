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
        int code = await OfficeImoToolApp.RunAsync(["report", "export", localized, Bindings, Output], Stream.Null, output, error);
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
        int code = await OfficeImoToolApp.RunAsync(["report", "export", Definition, Bindings, Output], Stream.Null, output, error);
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
    public void InvalidOrInexactRowsLeaveNoOutput(string row) {
        File.WriteAllText(Bindings, "{\"datasets\":{\"Sales\":[" + row + "]}}");
        Assert.Throws<InvalidDataException>(() => OfficeReportExport.Export(Definition, Bindings, Output));
        Assert.False(File.Exists(Output));
    }

    [Fact]
    public async Task RevokingPublicationAfterRenderingRemovesTheStagedFile() {
        File.WriteAllText(Bindings, """{"datasets":{"Sales":[{"Region":"East","Amount":42}]}}""");
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            OfficeReportExport.ExportAsync(Definition, Bindings, Output, new Revoked()));
        Assert.Equal(Bindings, Assert.Single(Directory.GetFiles(_root.FullName)));
    }

    private sealed class Revoked : IOfficePublicationGuard {
        private int _calls;
        public Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken cancellationToken) =>
            Task.FromResult(++_calls == 1);
    }
}
