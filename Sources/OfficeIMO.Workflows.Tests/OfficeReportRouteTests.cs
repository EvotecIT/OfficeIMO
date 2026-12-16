using OfficeIMO.Pdf;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Workflows;
using Xunit;

namespace OfficeIMO.Workflows.Tests;

public sealed class OfficeReportRouteTests : IDisposable {
    private readonly DirectoryInfo _root = Directory.CreateTempSubdirectory();
    private static string Definition => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Reporting", "RegionalSales.rdlc");
    private string Bindings => Path.Combine(_root.FullName, "data.json");
    public void Dispose() => _root.Delete(recursive: true);

    [Theory]
    [InlineData("pdf")]
    [InlineData("csv")]
    public async Task TheConverterExportsReportsWithRowsFromTheRouteOptions(string target) {
        OfficeWorkflow.RegisterConversions();
        Assert.Contains(OfficeConverter.Routes, route => route.Id == "report-" + target);
        string output = Path.Combine(_root.FullName, "sales." + target);

        OfficeConversionReport report = await OfficeConverter.ConvertAsync(Definition, output,
            new OfficeConversionOptions { RouteOptions = Rows(new Dictionary<string, object?> { ["Region"] = "North", ["Amount"] = 7.5m }) });

        Assert.Equal(output, report.OutputPath);
        string text;
        if (target == "pdf") {
            using var pdf = PdfDocument.Load(output);
            text = pdf.ExtractText();
            Assert.Equal(1, report.ItemsWritten);
        } else {
            text = File.ReadAllText(output);
        }
        Assert.Contains("North", text, StringComparison.Ordinal);
        Assert.Contains("7.5", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("""{"Region":"North","Amount":1e-29}""")]
    [InlineData("""{"Region":"North","Amount":9999999999999999999999999999.99}""")]
    [InlineData("""{"Region":"North","Amount":1,"Amount":2}""")]
    [InlineData("""{"Region":"North"}""")]
    [InlineData("""{"Region":"North","Amount":1,"Extra":2}""")]
    public async Task InvalidOrInexactRowsLeaveNoOutput(string row) {
        File.WriteAllText(Bindings, "{\"datasets\":{\"Sales\":[" + row + "]}}");
        string output = Path.Combine(_root.FullName, "report.pdf");
        OfficeWorkflow.RegisterConversions();
        await Assert.ThrowsAsync<InvalidDataException>(() => OfficeConverter.ConvertAsync(Definition, output,
            new OfficeConversionOptions { RouteOptions = new OfficeReportExportOptions { DataPath = Bindings } }));
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void CallerRowsNeedEveryField() {
        var row = new Dictionary<string, object?> { ["Region"] = "North", ["Amount"] = 7.5m };
        var options = Rows(row);
        Assert.Equal(7.5m, Load(Definition, options).ToDataTable().Rows[0]["Amount"]);
        row.Remove("Region");
        Assert.Contains("Region", Assert.Throws<InvalidDataException>(() => Load(Definition, options)).Message, StringComparison.Ordinal);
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
            Assert.Throws<InvalidDataException>(() => Load(report, text));
            return;
        }
        File.WriteAllText(Bindings, "{\"datasets\":{\"Sales\":[]},\"parameters\":{\"Value\":" + (type == "Float" ? expected : "\"" + value + "\"") + "}}");
        foreach (var options in new[] { text, new OfficeReportExportOptions { DataPath = Bindings } }) {
            using var stream = new MemoryStream();
            OfficeIMO.Reporting.Html.ReportHtmlExtensions.SaveAsHtml(Load(report, options), stream);
            Assert.Contains(expected, System.Text.Encoding.UTF8.GetString(stream.ToArray()), StringComparison.Ordinal);
        }
    }

    [Fact]
    public async Task AConversionNeverReplacesItsOwnDataFile() {
        File.WriteAllText(Bindings, "[]");
        OfficeWorkflow.RegisterConversions();
        await Assert.ThrowsAsync<ArgumentException>(() => OfficeConverter.ConvertAsync(Definition, Bindings, new OfficeConversionOptions {
            RouteOptions = new OfficeReportExportOptions { DataPath = Bindings }, FileConflict = OfficeFileConflictPolicy.Replace
        }));
        Assert.Equal("[]", File.ReadAllText(Bindings));
    }

    private static ReportDocument Load(string path, OfficeReportExportOptions options) {
        ReportDocument report = RdlReport.Load(path);
        return report.WithData(options.ReadData(report));
    }

    private static OfficeReportExportOptions Rows(params Dictionary<string, object?>[] rows) => new() {
        Data = new Dictionary<string, IEnumerable<IReadOnlyDictionary<string, object?>>> { [""] = rows }
    };
}
