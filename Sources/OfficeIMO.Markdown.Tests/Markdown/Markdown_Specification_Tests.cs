using System.Text.Json;
using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

/// <summary>
/// Runs every example of the CommonMark and GitHub Flavored Markdown specifications through the profile named
/// after it, with and without a syntax tree.
/// </summary>
public sealed class Markdown_Specification_Tests {
    private static readonly Lazy<IReadOnlyDictionary<int, SpecificationExample>> CommonMarkExamples =
        new(() => LoadExamples("CommonMark", "commonmark-0.31.2-spec.json"));
    private static readonly Lazy<IReadOnlyDictionary<int, SpecificationExample>> GitHubExamples =
        new(() => LoadExamples("GitHubFlavoredMarkdown", "gfm-0.29-spec.json"));

    /// <summary>GitHub Flavored Markdown examples the GitHub profile renders differently on purpose.</summary>
    private static readonly IReadOnlyDictionary<int, string> GitHubDifferences = CreateGitHubDifferences();

    private static IReadOnlyDictionary<int, string> CreateGitHubDifferences() {
        const string tagFilter = "The example is written without the tag filter, which the profile turns on.";
        const string autolink = "The example is written without bare autolinks, which the profile turns on.";
        const string nestedStrong = "cmark-gfm merges nested strong tags when it writes HTML; the profile keeps them, as CommonMark does.";
        var differences = new Dictionary<int, string>();
        foreach (int number in new[] { 140, 141, 142, 145, 147 }) differences.Add(number, tagFilter);
        foreach (int number in new[] { 398, 426, 434, 435, 436, 473, 474, 475, 477 }) differences.Add(number, nestedStrong);
        foreach (int number in new[] { 610, 616, 619, 620 }) differences.Add(number, autolink);
        return differences;
    }

    public static IEnumerable<object[]> GitHubExampleNumbers() =>
        GitHubExamples.Value.Values.Select(example => new object[] { example.Example, example.Section });

    public static IEnumerable<object[]> CommonMarkExampleNumbers() =>
        CommonMarkExamples.Value.Values.Select(example => new object[] { example.Example, example.Section });

    [Theory]
    [MemberData(nameof(CommonMarkExampleNumbers))]
    public void CommonMark_Profile_Renders_Every_Specification_Example(int number, string section) {
        Assert.NotEmpty(section);
        SpecificationExample example = CommonMarkExamples.Value[number];
        string expected = MarkdownSpecHtml.Normalize(example.Html);

        MarkdownParseInfo result = MarkdownReader.ParseWithSyntaxTree(example.Markdown, MarkdownLoadOptions.CreateCommonMarkProfile());
        Assert.Equal(expected, RenderCommonMark(result.Document));
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(result.FinalSyntaxTree);
        MarkdownInvariantAssert.SemanticTreeIsWellFormed(result.Document);
        if (result.Document.Blocks.Count > 0) {
            MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        }

        // The parse without a syntax tree takes its own paths through the block and inline parsers.
        Assert.Equal(expected, RenderCommonMark(ParseWithoutSyntaxTree(example.Markdown, MarkdownLoadOptions.CreateCommonMarkProfile())));
        Assert.Equal(expected, RenderCommonMark(ParseWithoutSyntaxTree(example.Markdown.Replace("\n", "\r\n"), MarkdownLoadOptions.CreateCommonMarkProfile())));
    }

    [Theory]
    [MemberData(nameof(GitHubExampleNumbers))]
    public void GitHub_Profile_Renders_Every_Specification_Example_Except_Listed_Differences(int number, string section) {
        Assert.NotEmpty(section);
        SpecificationExample example = GitHubExamples.Value[number];
        string expected = MarkdownSpecHtml.Normalize(example.Html);
        string actual = RenderGitHub(MarkdownDocument.Parse(example.Markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile()));
        string withoutSyntaxTree = RenderGitHub(ParseWithoutSyntaxTree(example.Markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile()));

        Assert.Equal(actual, withoutSyntaxTree);
        if (GitHubDifferences.TryGetValue(number, out string? reason)) {
            Assert.False(expected == actual, "Example " + number + " now matches; remove it from the list: " + reason);
        } else {
            Assert.Equal(expected, actual);
        }
    }

    // Block and inline structure the specification describes in prose but has no example for.
    [Theory]
    [InlineData("a\nb\n===\nc\n", "<h1>a b</h1><p>c</p>")]
    [InlineData("a\n\t- b\n", "<p>a - b</p>")]
    [InlineData("  - a\n- b\n", "<ul><li>a</li><li>b</li></ul>")]
    [InlineData("- a\n      b\n", "<ul><li>a b</li></ul>")]
    [InlineData("- a\n<br>b\n", "<ul><li>a <br />b</li></ul>")]
    [InlineData("- a\nb | c\n", "<ul><li>a b | c</li></ul>")]
    [InlineData("- a\n  -\n", "<ul><li><h2>a</h2></li></ul>")]
    [InlineData("- a\n===\n", "<ul><li>a ===</li></ul>")]
    [InlineData("- > a\nb\n", "<ul><li><blockquote><p>a b</p></blockquote></li></ul>")]
    [InlineData("- [a]: /u\n\n[a]\n", "<ul><li></li></ul><p><a href=\"/u\">a</a></p>")]
    [InlineData("-\ta\n\n  b\n", "<ul><li>a</li></ul><p>b</p>")]
    [InlineData("> a\n - b\n", "<blockquote><p>a</p></blockquote><ul><li>b</li></ul>")]
    [InlineData("> a\n      b\n", "<blockquote><p>a b</p></blockquote>")]
    [InlineData("> - # a\nb\n", "<blockquote><ul><li><h1>a</h1></li></ul></blockquote><p>b</p>")]
    [InlineData("> <div>\n> a\nb\n", "<blockquote><div> a</blockquote><p>b</p>")]
    [InlineData("> > a\n===\n", "<blockquote><blockquote><p>a ===</p></blockquote></blockquote>")]
    [InlineData("#\n-\n", "<h1></h1><ul><li></li></ul>")]
    [InlineData("[a]: )\n", "<p>[a]: )</p>")]
    [InlineData("[**a**] ![*b*]\n", "<p>[<strong>a</strong>] ![<em>b</em>]</p>")]
    [InlineData("~~a~~\n", "<p>~~a~~</p>")]
    [InlineData("a\\\\\nb\n", "<p>a\\ b</p>")]
    [InlineData("<a!b@c>\n", "<p><a href=\"mailto:a!b@c\">a!b@c</a></p>")]
    public void CommonMark_Profile_Follows_The_Block_And_Inline_Rules(string markdown, string html) {
        string expected = MarkdownSpecHtml.Normalize(html);

        Assert.Equal(expected, RenderCommonMark(MarkdownDocument.Parse(markdown, MarkdownLoadOptions.CreateCommonMarkProfile())));
        Assert.Equal(expected, RenderCommonMark(ParseWithoutSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile())));
    }

    // Addresses are links in text, but not in code, link destinations or link labels.
    [Theory]
    [InlineData("Run `npm i @a/b` and `git@example.com` now\n", "<p>Run <code>npm i @a/b</code> and <code>git@example.com</code> now</p>")]
    [InlineData("See [a](https://example.com/b) and `<c>`\nor `https://d.example`\n", "<p>See <a href=\"https://example.com/b\">a</a> and <code>&lt;c&gt;</code> or <code>https://d.example</code></p>")]
    [InlineData("`a` me@example.com `b`\n", "<p><code>a</code> <a href=\"mailto:me@example.com\">me@example.com</a> <code>b</code></p>")]
    [InlineData("[a](/b) https://example.com\n", "<p><a href=\"/b\">a</a> <a href=\"https://example.com\">https://example.com</a></p>")]
    [InlineData("\\`<b\nc>`\n", "<p>`<b c>`</p>")]
    public void GitHub_Profile_Links_Addresses_Only_In_Text(string markdown, string html) {
        string expected = MarkdownSpecHtml.Normalize(html);

        Assert.Equal(expected, RenderGitHub(MarkdownDocument.Parse(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())));
        Assert.Equal(expected, RenderGitHub(ParseWithoutSyntaxTree(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())));
    }

    // Notes written by GitHub indent their body by four columns, notes written by this library by two.
    [Theory]
    [InlineData("[^1]\n\n[^1]: a\n\n        code\n\n    b\n", "code\n")]
    [InlineData("[^1]\n\n[^1]: a\n\n      code\n", "code\n")]
    [InlineData("[^1]\n\n[^1]: a\n\n  b\n\n        code\n", "  code\n")]
    public void Footnote_Code_Starts_After_The_Indent_Of_The_Note(string markdown, string code) {
        MarkdownDocument document = MarkdownDocument.Parse(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile());

        Assert.Contains("<pre><code>" + code + "</code></pre>", RenderGitHub(document));
        Assert.Contains("<pre><code>" + code + "</code></pre>", RenderGitHub(MarkdownDocument.Parse(document.ToMarkdown(), MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())));
    }

    private static MarkdownDocument ParseWithoutSyntaxTree(string markdown, MarkdownLoadOptions options) {
        options.CaptureSyntaxTree = false;
        return MarkdownDocument.Parse(markdown, options);
    }

    private static string RenderCommonMark(MarkdownDocument document) =>
        MarkdownSpecHtml.Normalize(document.ToHtml(CommonMarkHtmlComparison.CreatePlainHtmlOptions()));

    private static string RenderGitHub(MarkdownDocument document) {
        MarkdownHtmlExportOptions options = GfmHtmlComparison.CreatePlainHtmlOptions();
        options.AdditionalAllowedLinkSchemes.AddRange(new[] { "a+b+c", "irc", "localhost", "made-up-scheme" });
        return MarkdownSpecHtml.Normalize(document.ToHtml(options));
    }

    private static IReadOnlyDictionary<int, SpecificationExample> LoadExamples(string folder, string file) {
        string path = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Markdown", "Fixtures", folder, file);
        var examples = JsonSerializer.Deserialize<List<SpecificationExample>>(File.ReadAllText(path), new JsonSerializerOptions {
            PropertyNameCaseInsensitive = true
        });
        return examples!.ToDictionary(example => example.Example);
    }

    private sealed class SpecificationExample {
        public int Example { get; set; }
        public string Section { get; set; } = string.Empty;
        public string Markdown { get; set; } = string.Empty;
        public string Html { get; set; } = string.Empty;
    }
}
