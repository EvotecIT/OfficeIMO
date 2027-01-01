using System.Text.Json;
using OfficeIMO.Pdf;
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
    public async Task FolderInspectionReportsUnreadableCrystalFilesAndRejectsConflictingModes() {
        string folder = _root.CreateSubdirectory("Nested").FullName;
        File.WriteAllBytes(Path.Combine(folder, "Invalid.rpt"), [1, 2, 3]);
        File.WriteAllText(Path.Combine(folder, "Other.rdl"), "<Report/>");
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int code = await OfficeImoToolApp.RunAsync(["report", "inspect", _root.FullName, "--find", "Items", "--recurse"],
            Stream.Null, output, error);
        Assert.True(code == 0, error.ToString());
        using var document = JsonDocument.Parse(output.ToArray());
        var entry = Assert.Single(document.RootElement.EnumerateArray());
        Assert.Equal("Invalid.rpt", Path.GetFileName(entry.GetProperty("relativePath").GetString()));
        Assert.Empty(entry.GetProperty("references").EnumerateArray());
        Assert.NotEmpty(entry.GetProperty("blockers").GetProperty("Load").EnumerateArray());
        Assert.NotEqual(0, await OfficeImoToolApp.RunAsync(["report", "inspect", _root.FullName, "--compare", "Other.rpt"],
            Stream.Null, output, error));
    }

    [Fact]
    public async Task KeyFilesNeverShowTheirContent() {
        string report = Path.Combine(_root.FullName, "sales.rpt"), key = Path.Combine(_root.FullName, "key.txt");
        File.WriteAllText(report, "not a report");
        File.WriteAllText(key, "not-the-expected-shape");
        using var output = new MemoryStream();
        using var error = new StringWriter();
        Assert.Equal(4, await OfficeImoToolApp.RunAsync(["report", "inspect", report, "--format-key-file", key], Stream.Null, output, error));
        Assert.DoesNotContain("expected-shape", error.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task AnExportNeverReplacesItsOwnDataFile() {
        File.WriteAllText(Bindings, "[]");
        using var output = new MemoryStream();
        using var error = new StringWriter();
        Assert.NotEqual(0, await OfficeImoToolApp.RunAsync(["report", "export", Definition, Bindings, "--data", Bindings, "--force"], Stream.Null, output, error));
        Assert.Equal("[]", File.ReadAllText(Bindings));
    }
}
