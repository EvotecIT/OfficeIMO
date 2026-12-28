using OfficeIMO.Jupyter.Html;
using OfficeIMO.Jupyter.Markdown;
using OfficeIMO.Jupyter.Word;
using OfficeIMO.Markdown;

namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterExportFidelityTests {
    [Fact]
    public void AuthoredNotebookKeepsWhatJupyterShows() {
        using JupyterDocument notebook = LoadAuthored("analysis-report.ipynb");
        OfficeConversionReport report = null!;
        using MarkdownDocument model = notebook.ToMarkdown(new JupyterMarkdownExportOptions { OnReport = value => report = value });
        string markdown = model.ToMarkdown().Replace("\r\n", "\n");

        Assert.False(report.HasLoss);
        Assert.Contains("# Quarterly sales report", markdown, StringComparison.Ordinal);
        Assert.Contains("[Documentation](https://example.com/docs)", markdown, StringComparison.Ordinal);
        Assert.Contains("![Logo](data:image/png;base64,", markdown, StringComparison.Ordinal);
        Assert.Contains("First line  \nsecond line, H<sub>2</sub>O", markdown, StringComparison.Ordinal);
        // Markdown inside an HTML element stays Markdown, with its math and code.
        Assert.Contains("## Method", markdown, StringComparison.Ordinal);
        Assert.Contains("$g = \\frac{b - a}{a}$, with *emphasis* and `a < b`", markdown, StringComparison.Ordinal);
        Assert.Equal("s = \\sum_{i=1}^{n} x_i", Assert.Single(model.DescendantsOfType<MathBlock>()).Content.Trim());
        Assert.Contains("print(\"<b>not markup</b>\")", markdown, StringComparison.Ordinal);
        Assert.Contains("<summary>Assumptions</summary>", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("editor note", markdown, StringComparison.Ordinal);

        string[] lines = markdown.Split('\n');
        Assert.Contains("|  |  | 2025 |  | 2026 |  |", lines);
        Assert.Contains("|  |  | units | value | units | value |", lines);
        Assert.Contains("| North | Lamp | 120 | 1440.5 | 131 | 1590.0 |", lines);
        Assert.Contains("|  | Table | 14 | 2100.0 | 19 | 2850.0 |", lines);

        string[] outputs = model.DescendantsOfType<CodeBlock>().Select(static block => block.Content.Replace("\r\n", "\n")).ToArray();
        Assert.Contains("100%|##########| 4/4 [00:00<00:00, 19.7it/s]", outputs);
        Assert.Contains("done\nsaved model", outputs);
        Assert.Contains("Collecting demo\nfull log\naXY\nready", outputs);
        Assert.DoesNotContain(outputs, static text => text.Contains('\u001b'));

        // Estimators show their text, HTML shows its content, and neither shows the name of a Python object.
        Assert.Contains("Pipeline(steps=[('scale', StandardScaler()), ('model', Ridge(alpha=0.5))])", outputs);
        Assert.DoesNotContain("please rerun", markdown, StringComparison.Ordinal);
        Assert.Contains("#### Forecast", markdown, StringComparison.Ordinal);
        Assert.Contains("data:image/gif;base64,", markdown, StringComparison.Ordinal);
        Assert.Contains("data:image/webp;base64,", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("IPython.core.display", markdown, StringComparison.Ordinal);

        Assert.Contains("Raw **HTML** footer", markdown, StringComparison.Ordinal);
        Assert.Contains("plain raw text", outputs);
        Assert.DoesNotContain("newpage", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void WordExportLeavesOutRawMarkupAndEmbedsEveryPicture() {
        using JupyterDocument notebook = LoadAuthored("analysis-report.ipynb");
        OfficeConversionReport report = null!;
        using OfficeIMO.Word.WordDocument word = notebook.ToWord(new JupyterWordExportOptions { OnReport = value => report = value });

        Assert.Equal(4, word.Images.Count);
        OfficeIMO.Word.WordTable table = word.Tables[1];
        Assert.Equal(new[] { true, true, true, false, false, false, false }, table.Rows.Select(static row => row.RepeatHeaderRow));
        Assert.Equal(OfficeIMO.Word.WordCellMerge.Restart, table.Rows[3].Cells[0].VerticalMerge);
        Assert.Equal(new[] { "", "Table", "14", "2100.0", "19", "2850.0" }, table.Rows[4].Cells
            .Select(static cell => string.Concat(cell.Paragraphs.Select(static paragraph => paragraph.Text))));
        Assert.DoesNotContain(word.Paragraphs, static paragraph => paragraph.Text.Contains("footer") || paragraph.Text.Contains("newpage"));
        Assert.Equal(new[] { "cells[14]", "cells[15]" }, report.Diagnostics
            .Where(static finding => finding.Code == "notebook-raw-cell-omitted").Select(static finding => finding.Location));
        OfficeDiagnostic animation = Assert.Single(report.Diagnostics, static finding => finding.Code == "notebook-image-animation");
        Assert.Equal(OfficeConversionLossKind.Approximation, animation.LossKind);
    }

    [Theory]
    // The traceback ends with the message, in color.
    [InlineData("ValueError", "bad input", "[\"\\u001b[0;31mValueError\\u001b[0m   Traceback (most recent call last)\",\"----> 1 check()\",\"\\u001b[0;31mValueError\\u001b[0m: bad input\"]",
        "ValueError   Traceback (most recent call last)\n----> 1 check()\nValueError: bad input")]
    [InlineData("ValueError", "bad input", "[]", "ValueError: bad input")]
    // A traceback can hold the call stack alone, or the message only as part of the code.
    [InlineData("ValueError", "bad input", "[\"at check()\",\"at main()\"]", "ValueError: bad input\nat check()\nat main()")]
    [InlineData("ValueError", "bad", "[\"ValueError\",\"raise ValueError('bad')\"]", "ValueError: bad\nValueError\nraise ValueError('bad')")]
    [InlineData("ValueError", " bad input", "[\"ValueError:  bad input\"]", "ValueError:  bad input")]
    [InlineData("ValueError", "bad input", "[\"ValueError:  bad input\"]", "ValueError:  bad input")]
    [InlineData("ValueError", "bad input", "[\"ValueError:\\tbad input\"]", "ValueError:\tbad input")]
    [InlineData("ValueError", "aba", "[\"ValueError: ababa\",\"aba\"]", "ValueError: ababa\naba")]
    [InlineData("KeyboardInterrupt", "", "[\"KeyboardInterrupt: \"]", "KeyboardInterrupt:")]
    public void ErrorOutputsShowTheMessageOnce(string name, string value, string traceback, string expected) {
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes(
            """{"cells":[{"cell_type":"code","execution_count":1,"metadata":{},"source":"","outputs":[{"output_type":"error","ename":""" +
            System.Text.Json.JsonSerializer.Serialize(name) + ",\"evalue\":" + System.Text.Json.JsonSerializer.Serialize(value) + ",\"traceback\":" + traceback +
            """}]}],"metadata":{},"nbformat":4,"nbformat_minor":4}"""));

        using MarkdownDocument model = notebook.ToMarkdown();

        Assert.Equal(expected, model.DescendantsOfType<CodeBlock>().Last().Content.Replace("\r\n", "\n").Trim());
    }

    [Fact]
    public void MathBesideHtmlInAMarkdownCellStaysMath() {
        const string environment = "\\begin{align}\na &= b\\ \\\\\nc &= d\n\\end{align}";
        string source = "Inline $x_i$ and <b>bold</b>\n\n<div>\n\n" + environment + "\n\n$$\\frac{a}{b}$$\n\n" +
            "<p>See <span class=\"math\">\\begin{equation}y\\end{equation}</span>, <span class=\"math\">\\begin{align}a % \\end{align}\n- b\\end{align} % end</span>, <span class=\"math\">\\(x\\ \\)</span> and <span class=\"math\">\\begin{bmatrix}1\\end{bmatrix}</span></p>\n\n</div>";
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes(
            """{"cells":[{"cell_type":"markdown","metadata":{},"source":""" + System.Text.Json.JsonSerializer.Serialize(source) + """}],"metadata":{},"nbformat":4,"nbformat_minor":4}"""));

        string markdown = Markdown(notebook).Replace("\r\n", "\n");
        Assert.Contains("$x_i$ and **bold**", markdown, StringComparison.Ordinal);
        Assert.Contains("\n\n" + environment + "\n\n", markdown, StringComparison.Ordinal);
        // Markdown reads math beside text only between dollar signs.
        const string beside = "See $$y$$, $$\\begin{aligned}a  - b\\end{aligned}$$, $x\\ {}$ and $$\\begin{bmatrix}1\\end{bmatrix}$$";
        Assert.Contains(beside, markdown, StringComparison.Ordinal);
        Assert.Equal(4, Assert.IsType<ParagraphBlock>(Assert.Single(MarkdownDocument.Parse(beside, new MarkdownLoadOptions { Math = true }).Blocks)).Inlines.Nodes.OfType<MathInline>().Count());
        Assert.Equal(7, notebook.ToHtml().Split(new[] { "<math" }, StringSplitOptions.None).Length - 1);
    }

    [Fact]
    public void UntrustedHtmlKeepsItsTextAndNothingActive() {
        using JupyterDocument notebook = LoadAuthored("untrusted-html.ipynb");
        OfficeConversionReport report = null!;
        string html = notebook.ToHtml(new JupyterHtmlExportOptions { OnReport = value => report = value });
        string content = html.Substring(html.IndexOf("<article", StringComparison.Ordinal));

        Assert.Equal(3, content.Split(new[] { "Visible text" }, StringSplitOptions.None).Length - 1);
        Assert.Contains("After", content, StringComparison.Ordinal);
        foreach (string unsafeText in new[] { "evil.invalid", "javascript:", "data:", "file:", "alert(", "onclick", "<script", "<iframe", "<object", "<form", "<svg", "<img" }) {
            Assert.DoesNotContain(unsafeText, content, StringComparison.OrdinalIgnoreCase);
        }
        foreach (string location in new[] { "cells[0]", "cells[1].outputs[0]", "cells[2]" }) {
            Assert.Contains(report.Diagnostics, finding => finding.Code == "notebook-image-reference" && finding.Location == location);
            Assert.Contains(report.Diagnostics, finding => finding.Code == "notebook-html-active-content" && finding.Location == location);
        }
    }

    [Theory]
    [InlineData("""{"text/html":"<div id='p'></div><p>Loading</p><script>draw()</script>","text/plain":"Figure(2 traces)"}""", "Figure(2 traces)")]
    [InlineData("""{"text/html":"<p>Shown</p><script>draw()</script>","text/plain":"<IPython.core.display.HTML object>"}""", "Shown")]
    [InlineData("""{"text/html":"<iframe src='https://example.com'></iframe><p>frame</p>","text/plain":"<IPython.lib.display.IFrame object>"}""", "IPython.lib.display.IFrame")]
    [InlineData("""{"text/html":"<style>p{}</style><div></div>","text/plain":"plain value"}""", "plain value")]
    [InlineData("""{"text/html":"<svg width='40' height='20'><rect width='40' height='20' fill='red'/></svg>","text/plain":"drawing"}""", "data:image/svg+xml;base64,")]
    public void HtmlOutputIsUsedOnlyWhenItShowsSomethingWithoutScripts(string data, string shown) {
        using JupyterDocument notebook = LoadOutput("""{"output_type":"display_data","metadata":{},"data":""" + data + "}");
        string markdown = Markdown(notebook);
        Assert.Contains(shown, markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("Loading", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("draw()", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void HiddenPartsFollowJupyterAndTheConfiguredTags() {
        using JupyterDocument notebook = LoadAuthored("analysis-report.ipynb");
        string standard = Markdown(notebook);
        Assert.Contains("only the output", standard, StringComparison.Ordinal);
        Assert.Contains("result of hidden source", standard, StringComparison.Ordinal);
        Assert.Contains("noisy()", standard, StringComparison.Ordinal);
        foreach (string hidden in new[] { "secret_setup", "collapsed_source", "noise", "Internal note" }) {
            Assert.DoesNotContain(hidden, standard, StringComparison.Ordinal);
        }

        string all = Markdown(notebook, new JupyterMarkdownExportOptions { IncludeHidden = true });
        foreach (string hidden in new[] { "secret_setup", "collapsed_source", "noise", "Internal note" }) {
            Assert.Contains(hidden, all, StringComparison.Ordinal);
        }

        var custom = new JupyterMarkdownExportOptions();
        custom.HiddenTags.Clear();
        custom.HiddenTags["remove_input"] = JupyterCellParts.All;
        string renamed = Markdown(notebook, custom);
        Assert.Contains("Internal note", renamed, StringComparison.Ordinal);
        Assert.DoesNotContain("only the output", renamed, StringComparison.Ordinal);
        // Hidden in Jupyter itself, whatever the tags are.
        Assert.DoesNotContain("collapsed_source", renamed, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("plain\ttext\r\nnext", "plain\ttext\nnext")]
    [InlineData("long line\rnew", "newg line")]
    [InlineData("long line\r\u001b[Knew", "new")]
    [InlineData("abc\u001b[2K\rdone", "done")]
    [InlineData("a\b\bbc", "bc")]
    [InlineData("\U0001F600x\ry", "yx")]
    [InlineData("\u001b[38;5;1mred\u001b[0m \u001b(Bnormal", "red normal")]
    [InlineData("\u001b]0;title\aafter \u001b]8;;https://example.com\u001b\\link\u001b]8;;\u001b\\", "after link")]
    [InlineData("\u001b]unfinished\nkept", "unfinished\nkept")]
    [InlineData("\u001bPprivate\nsecret\u001b\\shown", "shown")]
    [InlineData("\u0090private\u009cshown", "shown")]
    [InlineData("\u0098a\u009c1\u009eb\u009c2\u009fc\u009c3", "123")]
    [InlineData("a\u001b[5GX", "a   X")]
    [InlineData("\u001b[31ma\tb\u001b[0m\tc", "a\tb\tc")]
    [InlineData("\tX\r123", "123     X")]
    [InlineData("ab\r\tX", "ab      X")]
    [InlineData("abcdef\b\b\u001b[1K", "     f")]
    [InlineData("cut\u001b[31", "cut")]
    [InlineData("cut\u001b", "cut")]
    public void TerminalOutputShowsWhatTheTerminalShowed(string written, string shown) {
        using JupyterDocument notebook = JupyterDocument.Create();
        notebook.AddCodeCell("run()").AddOutput(JupyterOutput.CreateStream("stdout", written));
        using MarkdownDocument model = notebook.ToMarkdown(new JupyterMarkdownExportOptions { IncludeCode = false });
        Assert.Equal(shown, Assert.Single(model.DescendantsOfType<CodeBlock>()).Content.Replace("\r\n", "\n"));
    }

    [Fact]
    public void ShortControlSequencesCannotCauseUnboundedWork() {
        // A string without a terminator is searched up to the next one only, and its text stays.
        Assert.Equal("firstsecondend", Terminal("\u009dfirst\u009dsecond\u001b]\aend"));
        // One sequence adds or erases at most a wide terminal row.
        Assert.Equal(241, Terminal("\u001b[999999999GX").Length);
        Assert.Equal(new string('x', 4761) + new string(' ', 239), Terminal(new string('x', 5000) + "\u001b[1K"));
        // Erasing a long line leaves no long gap before the next text.
        Assert.Equal(241, Terminal(new string('x', 5000) + "\u001b[2KX").Length);
        // Padding is limited for the output as a whole.
        foreach (string written in new[] { "X", "\t" }) {
            Assert.InRange(Terminal(string.Concat(Enumerable.Repeat("\u001b[240G" + written + "\n", 10_000))).Length, 1024 * 1024, 1024 * 1024 + 20_000);
        }

        static string Terminal(string written) {
            using JupyterDocument notebook = JupyterDocument.Create();
            notebook.AddCodeCell("run()").AddOutput(JupyterOutput.CreateStream("stdout", written));
            using MarkdownDocument model = notebook.ToMarkdown(new JupyterMarkdownExportOptions { IncludeCode = false });
            return Assert.Single(model.DescendantsOfType<CodeBlock>()).Content;
        }
    }

    [Theory]
    [InlineData("<svg width='40' height='20'><svg width='20' height='20'><rect width='20' height='20'/></svg><rect x='30' width='9' height='9'/></svg>", 1)]
    [InlineData("<!-- <svg> --><svg width='40' height='20'><!-- </svg> --><rect width='40' height='20'/></svg>", 1)]
    [InlineData("<svg data-label='a > b' width='40' height='20'><rect width='40' height='20'/></svg><p>1 < 2</p><svg width='4' height='4'><rect width='4' height='4'/></svg>", 2)]
    [InlineData("<svg/><p title=\"<svg width='4' height='4'>\">text</p><textarea><svg></textarea>", 0)]
    public void DrawingsInHtmlAreReadAsWholeElements(string html, int pictures) {
        using JupyterDocument notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell(html + "\n\nAfter");
        OfficeConversionReport report = null!;
        string markdown = Markdown(notebook, new JupyterMarkdownExportOptions { OnReport = value => report = value });
        Assert.Equal(pictures, markdown.Split(new[] { "data:image/svg+xml;base64," }, StringSplitOptions.None).Length - 1);
        Assert.EndsWith("After", markdown.TrimEnd(), StringComparison.Ordinal);
        Assert.DoesNotContain(report.Diagnostics, static finding => finding.Code == "notebook-embedded-image");
    }

    [Theory]
    [InlineData("image/png", false)]
    [InlineData("image/png", true)]
    [InlineData("image/svg+xml", true)]
    public void EmbeddedImagesAreReadWithAndWithoutBase64(string mime, bool percent) {
        byte[] bytes = mime == "image/png"
            ? Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
            : Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='9' height='9'><rect width='9' height='9'/></svg>");
        string data = percent ? "," + string.Concat(bytes.Select(static value => "%" + value.ToString("X2"))) : ";base64," + Convert.ToBase64String(bytes);
        using JupyterDocument notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell("<img alt=\"dot\" src=\"data:" + mime + data + "\">");
        Assert.Contains("![dot](data:" + mime + ";base64,", Markdown(notebook), StringComparison.Ordinal);
    }

    [Fact]
    public async Task PythonNumbersOutsideJsonLoadAndSaveAsValuesJupyterReads() {
        byte[] source = Encoding.UTF8.GetBytes("""
            {"nbformat":4,"nbformat_minor":5,"metadata":{"values":[NaN, Infinity,-Infinity, 1.5]},"cells":[
              {"cell_type":"markdown","id":"a","metadata":{},"source":"NaN \"Infinity\" \\"}]}
            """);
        using JupyterDocument notebook = await JupyterDocument.LoadAsync(new MemoryStream(source));
        Assert.Equal("NaN \"Infinity\" \\", notebook.Cells[0].Source);
        Assert.Single(notebook.Diagnostics, static finding => finding.Code == "notebook-not-a-number");
        // The values are no fault in the structure.
        using (JupyterDocument strict = JupyterDocument.Load(source, new JupyterLoadOptions { RequireValidStructure = true })) {
            Assert.Single(strict.Diagnostics);
        }

        OfficeConversionReport report = null!;
        using var saved = new MemoryStream();
        report = notebook.Save(saved);
        Assert.Contains(report.Diagnostics, static finding => finding.Code == "notebook-not-a-number");
        using JsonDocument json = JsonDocument.Parse(saved.ToArray());
        Assert.Equal(new[] { "null", "1e999", "-1e999", "1.5" }, json.RootElement.GetProperty("metadata").GetProperty("values")
            .EnumerateArray().Select(static value => value.GetRawText()));
    }

    [Theory]
    [InlineData("""{"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[Nan]}""")]
    [InlineData("""{"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[NaN,]}""")]
    [InlineData("""{"nbformat":4,"text":"unfinished \""")]
    [InlineData("""{"nbformat":4,"nbformat_minor":5,"metadata":{"value":Infinity0},"cells":[]}""")]
    [InlineData("""{"nbformat":4,"nbformat_minor":5,"metadata":{"value":1Infinity},"cells":[]}""")]
    [InlineData("""{"nbformat":4,"nbformat_minor":5,"metadata":{"value":1-Infinity},"cells":[]}""")]
    public void InvalidJsonIsStillRefused(string source) =>
        Assert.Throws<OfficeInvalidFileException>(() => JupyterDocument.Load(Encoding.UTF8.GetBytes(source)));

    private static string Markdown(JupyterDocument notebook, JupyterMarkdownExportOptions? options = null) {
        using MarkdownDocument model = notebook.ToMarkdown(options);
        return model.ToMarkdown();
    }

    private static JupyterDocument LoadAuthored(string name) =>
        JupyterDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Authored", name));

    private static JupyterDocument LoadOutput(string output) => JupyterDocument.Load(Encoding.UTF8.GetBytes(
        """{"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[{"cell_type":"code","id":"a","metadata":{},"source":"","execution_count":null,"outputs":["""
        + output + "]}]}"));
}
