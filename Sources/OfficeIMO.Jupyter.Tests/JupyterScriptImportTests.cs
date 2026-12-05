using OfficeIMO.Jupyter.Import;

namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterScriptImportTests {
    [Fact]
    public void PolyglotProducerFixturePreservesOrderLanguagesAndKernelMetadataThroughJupyter() {
        var imported = JupyterImporter.Load(Fixture("Polyglot.dib"), JupyterImportFormat.PolyglotDib);
        using JupyterDocument notebook = imported.Value;
        Assert.False(imported.HasLoss);
        Assert.Equal("csharp", notebook.Language);
        Assert.Equal("csharp", notebook.Metadata["kernelInfo"].GetProperty("defaultKernelName").GetString());
        Assert.Collection(notebook.Cells,
            cell => AssertCell(cell, JupyterCellKind.Markdown, null, "* Markdown code"),
            cell => AssertCell(cell, JupyterCellKind.Code, "csharp", "// C# code"),
            cell => AssertCell(cell, JupyterCellKind.Code, "fsharp", "// F# code"),
            cell => AssertCell(cell, JupyterCellKind.Code, "pwsh", "# PowerShell code"),
            cell => AssertCell(cell, JupyterCellKind.Code, "javascript", "// JavaScript code"),
            cell => AssertCell(cell, JupyterCellKind.Code, "mermaid", "%% Mermaid code"));

        using JupyterDocument reopened = JupyterDocument.Load(notebook.ToBytes());
        Assert.Equal(notebook.Cells.Select(cell => (cell.Id, cell.Kind, cell.Language, cell.Source)),
            reopened.Cells.Select(cell => (cell.Id, cell.Kind, cell.Language, cell.Source)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PolyglotUsesDeclaredDefaultAndAliasWhileRetainingMagicSource(bool metadataFollowsSubmission) {
        const string metadataAndSource = """
            #!meta

            {"kernelInfo":{"defaultKernelName":"custom","items":[{"name":"custom","aliases":["cust"]}]}}

            #!cust

            call source
            #!import other.dib
            #!undeclared

            #!md

            # Notes

            #!cust

            second
            """;
        string source = metadataFollowsSubmission ? "#!csharp\n\nFirstSubmission();\n\n" + metadataAndSource : metadataAndSource;
        using JupyterDocument notebook = JupyterImporter.Load(Encoding.UTF8.GetBytes(source.Replace("\r\n", "\n").Replace("\n", "\r\n")),
            JupyterImportFormat.PolyglotDib).Value;

        Assert.Equal("custom", notebook.Language);
        var cells = notebook.Cells.AsEnumerable();
        if (metadataFollowsSubmission) {
            AssertCell(notebook.Cells[0], JupyterCellKind.Code, "csharp", "FirstSubmission();");
            cells = cells.Skip(1);
        }
        Assert.Collection(cells,
            cell => AssertCell(cell, JupyterCellKind.Code, "custom", "call source\n#!import other.dib\n#!undeclared"),
            cell => AssertCell(cell, JupyterCellKind.Markdown, null, "# Notes"),
            cell => AssertCell(cell, JupyterCellKind.Code, "custom", "second"));
    }

    [Fact]
    public void JupytextPreservesExplicitPairResultsAndStructuredMetadataThroughJupyter() {
        JupyterDocument imported;
        using (JupyterDocument companion = JupyterDocument.Load(Fixture("Paired.ipynb"))) {
            var result = JupyterImporter.Load(Fixture("Paired.py"), JupyterImportFormat.JupytextPercent,
                new JupyterImportOptions { PairedNotebook = companion });
            Assert.False(result.HasLoss);
            imported = result.Value;
            Assert.Equal(companion.Cells.Select(cell => (cell.Kind, cell.Source)),
                imported.Cells.Select(cell => (cell.Kind, cell.Source)));
        }

        using (imported)
        using (JupyterDocument reopened = JupyterDocument.Load(imported.ToBytes())) {
            Assert.Equal("Python 3", reopened.Metadata["kernelspec"].GetProperty("display_name").GetString());
            Assert.Equal("1.19.7", reopened.Metadata["jupytext"].GetProperty("text_representation").GetProperty("jupytext_version").GetString());
            Assert.Equal("10", reopened.Cells[1].Metadata["attributes"].GetProperty("n").GetString());
            Assert.True(reopened.Cells[1].Metadata["trusted"].GetBoolean());
            Assert.Equal(3, reopened.Cells[1].ExecutionCount);
            Assert.Collection(reopened.Cells[1].Outputs,
                output => Assert.Equal("Saved companion stream\n", output.Text),
                output => Assert.Equal(4, output.Data["application/json"].GetProperty("scalar").GetInt32()));
            Assert.StartsWith("%%time\n", reopened.Cells[2].Source);
            Assert.Equal("Saved second result\n", Assert.Single(reopened.Cells[2].Outputs).Text);
        }
    }

    [Fact]
    public void JupytextDiscoversNoCompanionAndRejectsStalePairAsAUnit() {
        string original = File.ReadAllText(Fixture("Paired.py"));
        using JupyterDocument sourceOnly = JupyterImporter.Load(Fixture("Paired.py"), JupyterImportFormat.JupytextPercent).Value;
        Assert.All(sourceOnly.Cells, cell => Assert.Empty(cell.Outputs));
        using JupyterDocument companion = JupyterDocument.Load(Fixture("Paired.ipynb"));
        string edited = original.Replace("second cell", "changed cell");
        var result = JupyterImporter.Load(Encoding.UTF8.GetBytes(edited), JupyterImportFormat.JupytextPercent,
            new JupyterImportOptions { PairedNotebook = companion });
        using JupyterDocument notebook = result.Value;

        Assert.True(result.HasLoss);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "notebook-companion-mismatch");
        Assert.Contains("changed cell", notebook.Cells[2].Source);
        Assert.All(notebook.Cells, cell => {
            Assert.Empty(cell.Outputs);
            Assert.Null(cell.ExecutionCount);
        });
    }

    [Fact]
    public void JupytextRequiresMatchingExplicitIdsForRepeatedSourceWithSavedResults() {
        using JupyterDocument companion = JupyterDocument.Load(Encoding.UTF8.GetBytes("""
            {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
              {"cell_type":"code","id":"first","source":"print(1)","metadata":{},"execution_count":1,"outputs":[]},
              {"cell_type":"code","id":"second","source":"print(1)","metadata":{},"execution_count":2,
               "outputs":[{"output_type":"stream","name":"stdout","text":"second result"}]}
            ]}
            """));
        var options = new JupyterImportOptions { PairedNotebook = companion };
        var ambiguous = JupyterImporter.Load(Encoding.UTF8.GetBytes("# %%\nprint(1)\n\n# %%\nprint(1)"),
            JupyterImportFormat.JupytextPercent, options);
        using JupyterDocument missingIds = ambiguous.Value;
        Assert.True(ambiguous.HasLoss);
        Assert.All(missingIds.Cells, cell => Assert.Null(cell.ExecutionCount));

        var identified = JupyterImporter.Load(Encoding.UTF8.GetBytes("# %% id=\"first\"\nprint(1)\n\n# %% id=\"second\"\nprint(1)"),
            JupyterImportFormat.JupytextPercent, options);
        using JupyterDocument withIds = identified.Value;
        Assert.False(identified.HasLoss);
        Assert.Equal("second", withIds.Cells[1].Id);
        Assert.Equal(2, withIds.Cells[1].ExecutionCount);
        Assert.Equal("second result", Assert.Single(withIds.Cells[1].Outputs).Text);
    }

    [Fact]
    public void JupytextExplicitIdsTakePrecedenceOverGeneratedIdsDuringPairing() {
        using JupyterDocument companion = JupyterDocument.Load(Encoding.UTF8.GetBytes("""
            {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
              {"cell_type":"code","id":"other","source":"print(1)","metadata":{},"execution_count":null,"outputs":[]},
              {"cell_type":"code","id":"cell-1","source":"print(2)","metadata":{},"execution_count":2,
               "outputs":[{"output_type":"stream","name":"stdout","text":"paired result"}]}
            ]}
            """));
        var result = JupyterImporter.Load(Encoding.UTF8.GetBytes("# %%\nprint(1)\n\n# %% id=\"cell-1\"\nprint(2)"),
            JupyterImportFormat.JupytextPercent, new JupyterImportOptions { PairedNotebook = companion });
        using JupyterDocument notebook = result.Value;
        Assert.False(result.HasLoss);
        Assert.Equal("cell-1", notebook.Cells[1].Id);
        Assert.NotEqual(notebook.Cells[1].Id, notebook.Cells[0].Id);
        Assert.Equal("paired result", Assert.Single(notebook.Cells[1].Outputs).Text);
    }

    [Theory]
    [InlineData("# %% language=\"bash\"\n# exit", "exit", "bash", null, false)]
    [InlineData("# %% language=\"R\" magic_args=\"-i values\"\n# sum(values)", "%%R -i values\nsum(values)", "R", null, true)]
    [InlineData("# %%\n# %%R\nprint(1)", "%%R\nprint(1)", "python", null, true)]
    [InlineData("# %% language=\"python\"\n# %%R\nprint(1)", "%%R\nprint(1)", "python", "python", true)]
    [InlineData("# %% language=\"R\"\n# sum(values)", "%%R\nsum(values)", "R", "python", true)]
    [InlineData("# %%\n# %%time\nprint(1)", "%%time\nprint(1)", "python", "r", false)]
    [InlineData("# %% {\"language\":null}\n1 + 1", "1 + 1", "python", "r", false)]
    [InlineData("# %% {\"language\":\" \"}\n# ordinary comment\n1 + 1", "# ordinary comment\n1 + 1", "python", "r", false)]
    public void JupytextPairsSavedResultsUsingEffectiveCellLanguages(string script, string source, string language,
        string? companionLanguage, bool matches) {
        using JsonDocument kernel = JsonDocument.Parse("""{"name":"python3","display_name":"Python 3","language":"python"}""");
        using JupyterDocument original = JupyterDocument.Create();
        original.SetMetadata("kernelspec", kernel.RootElement);
        JupyterCell saved = companionLanguage == null ? original.AddCodeCell(source) : original.AddCodeCell(source, companionLanguage);
        saved.ExecutionCount = 3;
        saved.AddOutput(JupyterOutput.CreateStream("stdout", "saved value"));
        using JupyterDocument companion = JupyterDocument.Load(original.ToBytes());

        var result = JupyterImporter.Load(Encoding.UTF8.GetBytes(script), JupyterImportFormat.JupytextPercent,
            new JupyterImportOptions { PairedNotebook = companion });
        using JupyterDocument notebook = result.Value;
        JupyterCell cell = Assert.Single(notebook.Cells);
        AssertCell(cell, JupyterCellKind.Code, language, source);
        if (matches) {
            Assert.False(result.HasLoss);
            Assert.Equal(3, cell.ExecutionCount);
            Assert.Equal("saved value", Assert.Single(cell.Outputs).Text);
        } else {
            Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "notebook-companion-mismatch");
            Assert.Null(cell.ExecutionCount);
            Assert.Empty(cell.Outputs);
        }
    }

    [Fact]
    public void JupytextSameLanguageAliasPreservesCodeComments() {
        const string code = "# This is a comment\nprint(1)";
        var result = JupyterImporter.Load(Encoding.UTF8.GetBytes("# %% language=\"py\"\n" + code),
            JupyterImportFormat.JupytextPercent);
        using JupyterDocument notebook = result.Value;
        Assert.False(result.HasLoss);
        AssertCell(Assert.Single(notebook.Cells), JupyterCellKind.Code, "py", code);
    }

    [Fact]
    public void JupytextRecognizesPinnedRJuliaAndTripleQuotedMarkdownExamples() {
        using JupyterDocument latex = JupyterImporter.Load(Fixture("Latex.py"), JupyterImportFormat.JupytextPercent).Value;
        Assert.Equal(3, latex.Cells.Count);
        Assert.All(latex.Cells, cell => Assert.Equal(JupyterCellKind.Markdown, cell.Kind));
        Assert.Contains(@"\begin{align}", latex.Cells[2].Source);
        Assert.Equal("r'''", latex.Cells[2].Metadata["cell_marker"].GetString());

        using JupyterDocument r = JupyterImporter.Load(Fixture("RNotebook.R"), JupyterImportFormat.JupytextPercent).Value;
        Assert.Equal("R", r.Language);
        Assert.Equal(4, r.Cells.Count);
        AssertCell(r.Cells[1], JupyterCellKind.Code, "r", "sum(1:10)");
        AssertCell(r.Cells[3], JupyterCellKind.Code, "r", string.Empty);

        using JupyterDocument julia = JupyterImporter.Load(Fixture("JuliaNotebook.jl"), JupyterImportFormat.JupytextPercent).Value;
        Assert.Equal(3, julia.Cells.Count);
        Assert.Contains("# %% not a boundary", julia.Cells[1].Source);
        AssertCell(julia.Cells[2], JupyterCellKind.Code, "julia", "sum(1:5)");
    }

    [Theory]
    [InlineData("a'")]
    [InlineData("a[1:end]'")]
    [InlineData("α̂'")]
    [InlineData("flag = true; value = !flag'")]
    [InlineData("for c in'\"'\n    println(c)\nend")]
    [InlineData(":(c isa'\"')")]
    [InlineData(":(T where'\"')")]
    [InlineData("for c in'''\n    println(c)\nend")]
    [InlineData("quote_char = '''")]
    [InlineData("fields = (; in = a); fields.in'")]
    [InlineData("value = in'")]
    public void JupytextJuliaApostrophesPreserveCellBoundariesAndCompanionResults(string code) {
        const string next = "println(22)";
        const string prefix = """"
            a = [1 2]
            α̂ = a
            label = '#'; description = """
            # %% remains inside the string
            """
            #=
            # %% remains inside the comment
            =#
            """";
        string source = prefix.Replace("\r\n", "\n") + "\n" + code;
        using JupyterDocument companion = JupyterDocument.Create();
        companion.AddCodeCell(source, "julia");
        JupyterCell saved = companion.AddCodeCell(next, "julia");
        saved.ExecutionCount = 2;
        saved.AddOutput(JupyterOutput.CreateStream("stdout", "22\n"));
        byte[] script = Encoding.UTF8.GetBytes("# %%\n" + source + "\n\n# %%\n" + next);

        var result = JupyterImporter.Load(script, JupyterImportFormat.JupytextPercent,
            new JupyterImportOptions { ScriptLanguage = "julia", PairedNotebook = companion });
        using JupyterDocument notebook = result.Value;
        Assert.False(result.HasLoss);
        Assert.Collection(notebook.Cells,
            cell => AssertCell(cell, JupyterCellKind.Code, "julia", source),
            cell => {
                AssertCell(cell, JupyterCellKind.Code, "julia", next);
                Assert.Equal(2, cell.ExecutionCount);
                Assert.Equal("22\n", Assert.Single(cell.Outputs).Text);
            });
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void JupytextOnlyKeepsPercentCommentsInsideClosedMarkdownFences(bool closeFence) {
        string fence = closeFence ? "# ```mermaid\n#     ```\n# %% inside chart\n#    ```" : "# ```mermaid";
        const string code = """"
            message = """
            ```
            # ```
            # %% still in the string
            """
            """";
        string source = "# %% [markdown]\n" + fence + "\n\n# %%\n" + code + "\n";

        using JupyterDocument notebook = JupyterImporter.Load(Encoding.UTF8.GetBytes(source), JupyterImportFormat.JupytextPercent).Value;
        Assert.Collection(notebook.Cells,
            cell => AssertCell(cell, JupyterCellKind.Markdown, null,
                closeFence ? "```mermaid\n    ```\n%% inside chart\n   ```" : "```mermaid"),
            cell => AssertCell(cell, JupyterCellKind.Code, "python", code.Replace("\r\n", "\n")));
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Scripts", name);

    private static void AssertCell(JupyterCell cell, JupyterCellKind kind, string? language, string source) {
        Assert.Equal(kind, cell.Kind);
        Assert.Equal(language, cell.Language);
        Assert.Equal(source, cell.Source);
    }
}
