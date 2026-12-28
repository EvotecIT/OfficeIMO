using System.Xml.Linq;
using OfficeIMO.Markdown;
using OfficeIMO.Jupyter.Import;
using OfficeIMO.Jupyter.Markdown;

namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterVendorImportTests {
    [Fact]
    public void DeepnoteSourceAndSnapshotImportIndependentlyWithStoredOutputs() {
        using JupyterDocument source = JupyterImporter.Load(Vendor("deepnote-hello.deepnote"), JupyterImportFormat.Deepnote);
        OfficeConversionResult<JupyterDocument> imported = JupyterTestImport.Load(Vendor("deepnote-hello.snapshot.deepnote"), JupyterImportFormat.Deepnote);
        using JupyterDocument snapshot = imported.Value;
        JupyterCell sourceCell = Assert.Single(source.Cells);
        JupyterCell snapshotCell = Assert.Single(snapshot.Cells);
        Assert.Equal(sourceCell.Id, snapshotCell.Id);
        Assert.Equal("print(\"Hello world!\")", snapshotCell.Source);
        Assert.Equal("python", snapshotCell.Language);
        Assert.Equal("1. Hello World - example", snapshot.Metadata["title"].GetString());
        Assert.Equal(1, snapshotCell.ExecutionCount);
        Assert.Empty(sourceCell.Outputs);
        JupyterOutput saved = Assert.Single(snapshotCell.Outputs);
        Assert.Equal(JupyterOutputKind.Stream, saved.Kind);
        Assert.Equal("Hello world!\n", saved.Text);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "notebook-deepnote-project-settings");
    }

    [Fact]
    public void DeepnoteRichSnapshotRoundTripsSavedAlternativesAndKeepsVendorPromptsInert() {
        OfficeConversionResult<JupyterDocument> imported = JupyterTestImport.Load(Vendor("deepnote-rich.snapshot.deepnote"), JupyterImportFormat.Deepnote);
        using JupyterDocument snapshot = imported.Value;
        Assert.Throws<OfficeConversionException>(() => snapshot.ToBytes());
        using JupyterDocument saved = JupyterDocument.Load(snapshot.ToBytes(new JupyterSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal("# Sales performance", saved.Cells[0].Source);
        JupyterCell table = Assert.Single(saved.Cells, cell => cell.ExecutionCount == 11);
        JupyterOutput result = Assert.Single(table.Outputs);
        Assert.Equal(11, result.ExecutionCount);
        JsonElement vendorTable = result.Data["application/vnd.deepnote.dataframe.v3+json"];
        Assert.Equal(3, vendorTable.GetProperty("column_count").GetInt32());
        Assert.Contains("text/plain", result.Data.Keys);
        JupyterCell figure = Assert.Single(saved.Cells, cell => cell.ExecutionCount == 12);
        Assert.StartsWith("iVBOR", Assert.Single(figure.Outputs).Data["image/png"].GetString(), StringComparison.Ordinal);
        JupyterCell prompt = Assert.Single(saved.Cells, cell =>
            cell.Metadata.TryGetValue("officeimo_deepnote_block_type", out JsonElement type) && type.GetString() == "agent");
        Assert.Empty(prompt.Source);
        Assert.StartsWith("You are a senior revenue analyst", prompt.Metadata["officeimo_deepnote_block_source"].GetString(), StringComparison.Ordinal);
        Assert.Contains("Executive readout", Assert.Single(prompt.Outputs).Text, StringComparison.Ordinal);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "notebook-deepnote-block-type");
    }

    [Fact]
    public void DeepnoteLegacyProjectsRequireAnExactNotebookIdAndSortNativeKeys() {
        byte[] bytes = Encoding.UTF8.GetBytes("""
            version: 1.0.0
            project:
              notebooks:
                - id: unused
                  blocks: []
                - id: target
                  blocks:
                    - {id: lower, type: sql, sortingKey: a0, content: select 1}
                    - {id: upper, type: markdown, sortingKey: A0, content: First}
                    - {id: tie, type: code, sortingKey: A0, content: second()}
            """);
        Assert.Equal(OfficeLimitOwners.Jupyter, Assert.Throws<OfficeInvalidFileException>(() => JupyterImporter.Load(bytes, JupyterImportFormat.Deepnote)).Owner);
        Assert.Equal(OfficeLimitOwners.Jupyter, Assert.Throws<OfficeInvalidFileException>(() => JupyterImporter.Load(bytes, JupyterImportFormat.Deepnote,
            new JupyterImportOptions { DeepnoteNotebookId = "Target" })).Owner);
        using JupyterDocument notebook = JupyterImporter.Load(bytes, JupyterImportFormat.Deepnote,
            new JupyterImportOptions { DeepnoteNotebookId = "target" });
        Assert.Equal(new[] { "upper", "tie", "lower" }, notebook.Cells.Select(cell => cell.Id));
        Assert.Equal("sql", notebook.Cells[2].Language);
        Assert.Equal("select 1", notebook.Cells[2].Source);
    }

    [Fact]
    public void DeepnoteRejectsAliasesInThePortableProfile() {
        byte[] bytes = Encoding.UTF8.GetBytes("""
            version: 1.0.0
            project:
              notebooks:
                - id: notebook
                  blocks:
                    - {type: code, sortingKey: a0, content: &source print(1)}
                    - {type: code, sortingKey: a1, content: *source}
            """);
        Assert.Equal(OfficeLimitOwners.Jupyter, Assert.Throws<OfficeInvalidFileException>(() => JupyterImporter.Load(bytes, JupyterImportFormat.Deepnote)).Owner);
    }

    [Fact]
    public void DeepnoteOnlyProjectsImageBlocksWithEmbeddedContent() {
        byte[] bytes = Encoding.UTF8.GetBytes("""
            version: 1.0.0
            project:
              notebooks:
                - id: notebook
                  blocks:
                    - type: image
                      sortingKey: a0
                      metadata:
                        deepnote_img_src: data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==
                    - type: image
                      sortingKey: a1
                      metadata:
                        deepnote_img_src: neighboring-file.png
            """);
        OfficeConversionResult<JupyterDocument> imported = JupyterTestImport.Load(bytes, JupyterImportFormat.Deepnote);
        using JupyterDocument notebook = imported.Value;
        Assert.Single(notebook.Cells[0].Attachments);
        Assert.Empty(notebook.Cells[1].Attachments);
        using MarkdownDocument exported = notebook.ToMarkdown();
        Assert.Single(exported.Blocks, block => block is ImageBlock);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "notebook-deepnote-image");
    }

    [Fact]
    public void ZeppelinNativeSavedSqlResultsProjectAsTablesAndKeepExactTsv() {
        using JupyterDocument notebook = JupyterImporter.Load(Vendor("zeppelin-spark.zpln"), JupyterImportFormat.Zeppelin);
        Assert.Equal("2. Spark Basic Features", notebook.Metadata["title"].GetString());
        Assert.Equal(JupyterCellKind.Markdown, notebook.Cells[0].Kind);
        Assert.Equal("scala", notebook.Cells[1].Language);
        JupyterCell query = notebook.Cells[2];
        Assert.Equal("sql", query.Language);
        Assert.StartsWith("select age, count(1)", query.Source, StringComparison.Ordinal);
        JupyterOutput table = Assert.Single(query.Outputs);
        Assert.StartsWith("age\tvalue\n19\t4", table.Data["text/plain"].GetString(), StringComparison.Ordinal);
        using MarkdownDocument exported = notebook.ToMarkdown(new JupyterMarkdownExportOptions { IncludeCode = false });
        Assert.Contains(exported.Blocks, block => block is TableBlock);
        string markdown = exported.ToMarkdown();
        Assert.Contains("| age | value |", markdown, StringComparison.Ordinal);
        Assert.Contains("| 19 | 4 |", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ZeppelinInputMustBeValidUtf8EvenWhereItIsNotUsed() {
        byte[] input = System.Text.Encoding.UTF8.GetBytes("""{"id":"i","name":"n","unused":"~","paragraphs":[]}""");
        JupyterImporter.Load(new MemoryStream(input), JupyterImportFormat.Zeppelin).Dispose();
        input[Array.IndexOf(input, (byte)'~')] = 0xFF;
        Assert.Throws<OfficeInvalidFileException>(() => JupyterImporter.Load(new MemoryStream(input), JupyterImportFormat.Zeppelin));
        await Assert.ThrowsAsync<OfficeInvalidFileException>(() => JupyterImporter.LoadAsync(new MemoryStream(input), JupyterImportFormat.Zeppelin));
    }

    [Fact]
    public void ZeppelinNativeRasterActivatesTheNotebookImageProjectionWithoutExecution() {
        using JupyterDocument notebook = JupyterImporter.Load(Vendor("zeppelin-image.zpln"), JupyterImportFormat.Zeppelin);
        JupyterCell cell = Assert.Single(notebook.Cells, entry => entry.Id == "paragraph_1623916874799_812799753");
        Assert.Equal("python", cell.Language);
        Assert.Contains("%matplotlib inline", cell.Source, StringComparison.Ordinal);
        Assert.StartsWith("iVBOR", Assert.Single(cell.Outputs).Data["image/png"].GetString(), StringComparison.Ordinal);
        using MarkdownDocument exported = notebook.ToMarkdown(new JupyterMarkdownExportOptions { IncludeCode = false });
        Assert.Contains(exported.Blocks, block => block is ImageBlock);
    }

    [Theory]
    [InlineData(JupyterImportFormat.Deepnote, "utf-8")]
    [InlineData(JupyterImportFormat.Deepnote, "utf-16")]
    [InlineData(JupyterImportFormat.Deepnote, "utf-32")]
    [InlineData(JupyterImportFormat.Zeppelin, "utf-8")]
    [InlineData(JupyterImportFormat.Zeppelin, "utf-16")]
    [InlineData(JupyterImportFormat.Zeppelin, "utf-32")]
    public void VendorSvgDataUrisRoundTripAsRenderableJupyterXml(JupyterImportFormat format, string encoding) {
        const string svg = """<svg xmlns="http://www.w3.org/2000/svg" width="8" height="9"><!-- Zażółć 🙂 --><rect width="8" height="9" fill="red"/></svg>""";
        byte[] image = encoding == "utf-32"
            ? Encoding.UTF32.GetPreamble().Concat(Encoding.UTF32.GetBytes(svg)).ToArray()
            : Encoding.GetEncoding(encoding).GetBytes($"""<?xml version="1.0" encoding="{encoding}"?>""" + svg);
        string uri = "data:image/svg+xml;base64," + Convert.ToBase64String(image);

        var imported = JupyterTestImport.Load(VendorImageInput(format, uri), format);
        using JupyterDocument notebook = imported.Value;
        Assert.False(imported.HasLoss);
        using JupyterDocument reopened = JupyterDocument.Load(notebook.ToBytes());
        JupyterCell cell = Assert.Single(reopened.Cells);
        var mime = format == JupyterImportFormat.Deepnote
            ? Assert.Single(cell.Attachments).Value : Assert.Single(cell.Outputs).Data;
        XElement stored = XElement.Parse(mime["image/svg+xml"].GetString()!);
        Assert.True(XNode.DeepEquals(XElement.Parse(svg), stored));

        using MarkdownDocument exported = reopened.ToMarkdown(new JupyterMarkdownExportOptions { IncludeCode = false });
        Assert.Single(exported.Blocks, block => block is ImageBlock);
    }

    [Theory]
    [InlineData(JupyterImportFormat.Deepnote, "notebook-deepnote-image")]
    [InlineData(JupyterImportFormat.Zeppelin, "notebook-zeppelin-result")]
    public void VendorSvgNormalizationReportsImagesThatExpandPastTheInputByteLimit(JupyterImportFormat format, string diagnosticCode) {
        const int limit = 4_096;
        string svg = """<svg xmlns="http://www.w3.org/2000/svg" width="8" height="9" data-label='""" + new string('"', 1_000)
            + """'><rect width="8" height="9"/></svg>""";
        string uri = "data:image/svg+xml;base64," + Convert.ToBase64String(Encoding.UTF8.GetBytes(svg));
        byte[] input = VendorImageInput(format, uri);
        Assert.True(input.Length < limit);

        var imported = JupyterTestImport.Load(input, format, new JupyterImportOptions {
            Limits = new JupyterLoadOptions { MaxInputBytes = limit }
        });
        using JupyterDocument notebook = imported.Value;
        JupyterCell cell = Assert.Single(notebook.Cells);
        Assert.Empty(cell.Attachments);
        Assert.Empty(cell.Outputs);
        Assert.Contains(imported.Report.Diagnostics, diagnostic => diagnostic.Code == diagnosticCode &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void ZeppelinReportsUnsupportedSavedResultsAndCountsThemAgainstImportLimits() {
        byte[] bytes = Encoding.UTF8.GetBytes("""
            {"id":"synthetic","name":"Bounded result","paragraphs":[{
              "text":"%sh\nthis is saved source","status":"ERROR",
              "results":{"code":"ERROR","msg":[
                {"type":"ANGULAR","data":"<script>unexpected()</script>"},
                {"type":"TEXT","data":"previous run failed"}
              ]}
            }]}
            """);
        OfficeConversionResult<JupyterDocument> imported = JupyterTestImport.Load(bytes, JupyterImportFormat.Zeppelin);
        using JupyterDocument notebook = imported.Value;
        JupyterCell cell = Assert.Single(notebook.Cells);
        Assert.Equal("this is saved source", cell.Source);
        JupyterOutput failure = Assert.Single(cell.Outputs);
        Assert.Equal(JupyterOutputKind.Error, failure.Kind);
        Assert.Equal("previous run failed", failure.ErrorValue);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "notebook-zeppelin-result" &&
            item.Location == "paragraphs[0].results.msg[0]");
        Assert.Equal("MaxOutputsPerCell", Assert.Throws<OfficeLimitExceededException>(() => JupyterImporter.Load(bytes, JupyterImportFormat.Zeppelin,
            new JupyterImportOptions { Limits = new JupyterLoadOptions { MaxOutputsPerCell = 1 } })).LimitName);
        Assert.Equal(OfficeLimitOwners.Jupyter, Assert.Throws<OfficeInvalidFileException>(() => JupyterImporter.Load(Encoding.UTF8.GetBytes("{\"paragraphs\":[]}"),
            JupyterImportFormat.Zeppelin)).Owner);
    }

    [Fact]
    public void ZeppelinImagesUseStandardBase64WhenTheSourceHasUnusedBits() {
        const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
        byte[] input = VendorImageInput(JupyterImportFormat.Zeppelin, png.Replace("ggg==", "ggh=="));

        using JupyterDocument notebook = JupyterImporter.Load(input, JupyterImportFormat.Zeppelin);

        Assert.Equal(png, Assert.Single(Assert.Single(notebook.Cells).Outputs).Data["image/png"].GetString());
    }

    private static byte[] VendorImageInput(JupyterImportFormat format, string uri) => Encoding.UTF8.GetBytes(
        format == JupyterImportFormat.Deepnote ? $$$"""
            version: 1.0.0
            project:
              notebooks:
                - id: notebook
                  blocks:
                    - type: image
                      sortingKey: a0
                      metadata:
                        deepnote_img_src: {{{uri}}}
            """ : $$$"""
            {"id":"book","name":"Saved chart","paragraphs":[{"id":"chart","text":"%python\nplot()",
              "results":{"msg":[{"type":"IMG","data":"{{{uri}}}"}]}}]}
            """);

    private static string Vendor(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Vendors", name);
}
