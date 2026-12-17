using OfficeIMO.Markdown;
using OfficeIMO.Jupyter.Markdown;
using System.Text;
using Xunit;

namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterMarkdownProjectionTests {
    private static string MarkdownText(JupyterDocument notebook, JupyterMarkdownExportOptions? options = null) =>
        MarkdownText(notebook, options, out _);

    private static string MarkdownText(JupyterDocument notebook, JupyterMarkdownExportOptions? options, out OfficeConversionReport report) {
        using var destination = new MemoryStream();
        report = notebook.SaveAsMarkdown(destination, options);
        return Encoding.UTF8.GetString(destination.ToArray());
    }

    [Fact]
    public async Task AsyncProjectionPairsTheModelWithItsOwnDiagnostics() {
        using var notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell("A notebook with ![missing](attachment:missing.png)");
        var options = new JupyterMarkdownExportOptions { OnReport = _ => throw new InvalidOperationException("Unexpected callback") };
        var converted = await notebook.ToMarkdownAsync(options);
        using var model = converted.Value;
        Assert.Contains("A notebook", model.ToMarkdown(), StringComparison.Ordinal);
        Assert.Contains(converted.Report.Diagnostics, finding => finding.Code == "notebook-attachment-unavailable");
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            notebook.ToMarkdownAsync(options, new CancellationToken(true)));
    }

    [Fact]
    public async Task TextExportPreservesAuthoredCellSpellingAndKeepsSavedOutputs() {
        const string source = "Heading  \r\n=======\r\n\r\n*literal dialect*  \r\n<div>retained Markdown source</div>";
        using JupyterDocument notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell(source);
        notebook.AddCodeCell("generate()").AddOutput(JupyterOutput.CreateStream("stdout", "saved-result"));
        using var destination = new MemoryStream();

        OfficeConversionReport report = await notebook.SaveAsMarkdownAsync(destination, new JupyterMarkdownExportOptions {
            PreserveMarkdownSource = true
        });
        string markdown = Encoding.UTF8.GetString(destination.ToArray());

        Assert.StartsWith(source, markdown, StringComparison.Ordinal);
        Assert.Contains("generate()", markdown, StringComparison.Ordinal);
        Assert.Contains("saved-result", markdown, StringComparison.Ordinal);
        Assert.True(markdown.IndexOf("generate()", StringComparison.Ordinal) < markdown.IndexOf("saved-result", StringComparison.Ordinal));
        Assert.DoesNotContain("=======", MarkdownText(notebook), StringComparison.Ordinal);
        Assert.False(report.HasLoss);
    }

    [Fact]
    public async Task EveryMarkdownFormStopsAtTheSameOutputLimit() {
        using JupyterDocument notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell("Za\u017c\u00f3\u0142\u0107");
        int size = Encoding.UTF8.GetByteCount(MarkdownText(notebook));
        var exact = new JupyterMarkdownExportOptions { MaxOutputBytes = size };
        var tooSmall = new JupyterMarkdownExportOptions { MaxOutputBytes = size - 1 };

        using var destination = new MemoryStream();
        await notebook.SaveAsMarkdownAsync(destination, exact);
        Assert.Equal(MarkdownText(notebook, exact), Encoding.UTF8.GetString(destination.ToArray()));
        Assert.Throws<OfficeConversionException>(() => MarkdownText(notebook, tooSmall));
        await Assert.ThrowsAsync<OfficeConversionException>(() => notebook.SaveAsMarkdownAsync(new MemoryStream(), tooSmall));

        using var syncDestination = new MemoryStream();
        notebook.SaveAsMarkdown(syncDestination, exact);
        Assert.Equal(destination.ToArray(), syncDestination.ToArray());
        Assert.Throws<OfficeConversionException>(() => notebook.SaveAsMarkdown(new MemoryStream(), tooSmall));
        string path = Path.Combine(Path.GetTempPath(), "officeimo-notebook-" + Guid.NewGuid().ToString("N") + ".md");
        try {
            OfficeConversionReport report = notebook.SaveAsMarkdown(path, exact);
            Assert.Equal(Path.GetFullPath(path), report.OutputPath);
            Assert.Equal(destination.ToArray(), File.ReadAllBytes(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void ProjectedImagesUseStandardBase64WhenTheSourceHasUnusedBits() {
        const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes("""
            {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
              {"id":"prose","cell_type":"markdown","metadata":{},"source":"![Plot](attachment:one.png)",
               "attachments":{"one.png":{"image/png":"PAYLOAD"}}}]}
            """.Replace("PAYLOAD", png.Replace("ggg==", "ggh=="))));

        using MarkdownDocument result = notebook.ToMarkdown(new JupyterMarkdownExportOptions());

        Assert.Contains("data:image/png;base64," + png, result.ToMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void ProjectsCellLocalAttachmentsAndHtmlTablesWithoutMaterializingExternalImages() {
        const string tinyPng = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes("""
            {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
              {"id":"prose","cell_type":"markdown","metadata":{},
               "source":"# Lab\n\n![Local plot][plot]\n\n[plot]: attachment:one.png\n\n![External](https://example.invalid/figure.png)",
               "attachments":{"one.png":{"image/png":"PAYLOAD"}}},
              {"id":"other","cell_type":"markdown","metadata":{},"source":"![Unavailable](attachment:one.png)"},
              {"id":"report","cell_type":"code","metadata":{},"execution_count":1,"source":"private_code()","outputs":[
                 {"output_type":"display_data","metadata":{},"data":{
                   "text/html":"<table><tr><th>Sample</th><th>Weight</th></tr><tr><td>Alpha</td><td>42</td></tr></table>",
                   "text/plain":"TABLE_FALLBACK"}}
              ]}]}
            """.Replace("PAYLOAD", tinyPng)));

        OfficeConversionReport report = null!;
        using MarkdownDocument result = notebook.ToMarkdown(new JupyterMarkdownExportOptions { IncludeCode = false, OnReport = r => report = r });
        string markdown = result.ToMarkdown();
        Assert.Contains("data:image/png;base64,", markdown, StringComparison.Ordinal);
        Assert.Contains("Local plot", markdown, StringComparison.Ordinal);
        Assert.Contains("Unavailable", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("example.invalid", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("private_code", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("TABLE_FALLBACK", markdown, StringComparison.Ordinal);
        Assert.Single(result.DescendantsOfType<TableBlock>());
        Assert.Contains("Alpha", markdown, StringComparison.Ordinal);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "notebook-image-reference" && diagnostic.Location == "cells[0]");
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "notebook-attachment-unavailable" && diagnostic.Location == "cells[1]");

        string sourceText = MarkdownText(notebook, new JupyterMarkdownExportOptions { PreserveMarkdownSource = true }, out OfficeConversionReport sourceReport);
        Assert.Contains("[plot]: attachment:one.png", sourceText, StringComparison.Ordinal);
        Assert.DoesNotContain("data:image/png", sourceText, StringComparison.Ordinal);
        Assert.Contains(sourceReport.Diagnostics, diagnostic =>
            diagnostic.Code == "notebook-source-attachments-omitted" && diagnostic.Location == "cells[0]");
    }
}
