using System.Text.Json;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Word.Markdown;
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
    private static readonly IReadOnlyDictionary<int, (string Html, string Reason)> GitHubDifferences = CreateGitHubDifferences();

    private static IReadOnlyDictionary<int, (string Html, string Reason)> CreateGitHubDifferences() {
        const string tagFilter = "The example is written without the tag filter, which the profile turns on.";
        const string autolink = "The example is written without bare autolinks, which the profile turns on.";
        const string nestedStrong = "cmark-gfm merges nested strong tags when it writes HTML; the profile keeps them, as CommonMark does.";
        return new Dictionary<int, (string Html, string Reason)> {
            [140] = ("&lt;script type=\"text/javascript\"> // JavaScript example document.getElementById(\"demo\").innerHTML = \"Hello JavaScript!\"; &lt;/script><p>okay</p>", tagFilter),
            [141] = ("&lt;style type=\"text/css\"> h1 {color:red;} p {color:blue;} &lt;/style><p>okay</p>", tagFilter),
            [142] = ("&lt;style type=\"text/css\"> foo", tagFilter),
            [145] = ("&lt;style>p{color:red;}&lt;/style><p><em>foo</em></p>", tagFilter),
            [147] = ("&lt;script> foo &lt;/script>1. *bar*", tagFilter),
            [398] = ("<p><strong>foo, <strong>bar</strong>, baz</strong></p>", nestedStrong),
            [426] = ("<p>foo<strong><strong><strong>bar</strong></strong></strong>***baz</p>", nestedStrong),
            [434] = ("<p><strong>foo <strong>bar</strong> baz</strong></p>", nestedStrong),
            [435] = ("<p><strong><strong>foo</strong> bar</strong></p>", nestedStrong),
            [436] = ("<p><strong>foo <strong>bar</strong></strong></p>", nestedStrong),
            [473] = ("<p><strong><strong>foo</strong></strong></p>", nestedStrong),
            [474] = ("<p><strong><strong>foo</strong></strong></p>", nestedStrong),
            [475] = ("<p><strong><strong><strong>foo</strong></strong></strong></p>", nestedStrong),
            [477] = ("<p><em><strong><strong>foo</strong></strong></em></p>", nestedStrong),
            [610] = ("<p>&lt;<a href=\"http://foo.bar/baz\">http://foo.bar/baz</a> bim&gt;</p>", autolink),
            [616] = ("<p>&lt; <a href=\"http://foo.bar\">http://foo.bar</a> &gt;</p>", autolink),
            [619] = ("<p><a href=\"http://example.com\">http://example.com</a></p>", autolink),
            [620] = ("<p><a href=\"mailto:foo@bar.example.com\">foo@bar.example.com</a></p>", autolink)
        };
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

        Assert.Equal(expected, RenderCommonMark(MarkdownDocument.Parse(result.Document.ToMarkdown(), MarkdownLoadOptions.CreateCommonMarkProfile())));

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
        string actual = RenderGitHub(MarkdownReader.ParseWithSyntaxTree(example.Markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile()).Document);
        string withoutSyntaxTree = RenderGitHub(ParseWithoutSyntaxTree(example.Markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile()));

        Assert.Equal(actual, withoutSyntaxTree);
        Assert.Equal(actual, RenderGitHub(MarkdownDocument.Parse(
            ParseWithoutSyntaxTree(example.Markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile()).ToMarkdown(),
            MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())));
        if (GitHubDifferences.TryGetValue(number, out var difference)) {
            Assert.False(expected == actual, "Example " + number + " now matches; remove it from the list: " + difference.Reason);
            Assert.Equal(MarkdownSpecHtml.Normalize(difference.Html), actual);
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
    [InlineData("- a\n  ## b\n  c\n- d\n", "<ul><li>a<h2>b</h2>c</li><li>d</li></ul>")]
    [InlineData("1. a\n   ***\n   # b\n", "<ol><li>a<hr /><h1>b</h1></li></ol>")]
    [InlineData("- a\n  #b\n      # c\n", "<ul><li>a #b # c</li></ul>")]
    [InlineData("- a\n  ---\n", "<ul><li><h2>a</h2></li></ul>")]
    [InlineData("- <div>\n  # a\n  </div>\n", "<ul><li><div> # a </div></li></ul>")]
    [InlineData("- ```\n  # a\n  ```\n", "<ul><li><pre><code># a\n</code></pre></li></ul>")]
    [InlineData("- # a\n  # b\n", "<ul><li><h1>a</h1><h1>b</h1></li></ul>")]
    [InlineData("- `a\n  b`\n", "<ul><li><code>a b</code></li></ul>")]
    [InlineData("- > a\nb\n", "<ul><li><blockquote><p>a b</p></blockquote></li></ul>")]
    [InlineData("- [a]: /u\n\n[a]\n", "<ul><li></li></ul><p><a href=\"/u\">a</a></p>")]
    [InlineData("-\ta\n\n  b\n", "<ul><li>a</li></ul><p>b</p>")]
    [InlineData("> a\n - b\n", "<blockquote><p>a</p></blockquote><ul><li>b</li></ul>")]
    [InlineData("> a\n      b\n", "<blockquote><p>a b</p></blockquote>")]
    [InlineData("> - # a\nb\n", "<blockquote><ul><li><h1>a</h1></li></ul></blockquote><p>b</p>")]
    [InlineData("> <div>\n> a\nb\n", "<blockquote><div> a</blockquote><p>b</p>")]
    [InlineData("> > a\n===\n", "<blockquote><blockquote><p>a ===</p></blockquote></blockquote>")]
    [InlineData("> a\n2. b\n", "<blockquote><p>a</p></blockquote><ol start=\"2\"><li>b</li></ol>")]
    [InlineData("> a\n    b\nc\n", "<blockquote><p>a b c</p></blockquote>")]
    [InlineData("- > a\n      b\n  c\n", "<ul><li><blockquote><p>a b c</p></blockquote></li></ul>")]
    [InlineData("- a\n\n  > b\n  > <span>\n  c\n", "<ul><li><p>a</p><blockquote><p>b <span> c</p></blockquote></li></ul>")]
    [InlineData("> > a\n> > <span>\nb\n", "<blockquote><blockquote><p>a <span> b</p></blockquote></blockquote>")]
    [InlineData("> > a\n> > <span>\n> b\n", "<blockquote><blockquote><p>a <span> b</p></blockquote></blockquote>")]
    [InlineData("> > <span>\nb\n", "<blockquote><blockquote><span></blockquote></blockquote><p>b</p>")]
    [InlineData("-     a\n      *b*\n", "<ul><li><pre><code>a\n*b*\n</code></pre></li></ul>")]
    [InlineData("-     a\n\n      - b\n", "<ul><li><pre><code>a\n\n- b\n</code></pre></li></ul>")]
    [InlineData("-     a\n      b\nc\n", "<ul><li><pre><code>a\nb\n</code></pre></li></ul><p>c</p>")]
    [InlineData("<pre>\n- [a]: /x\n[a]: /y\n</pre>\n\n[a]\n\n[a]: /u\n", "<pre>\n- [a]: /x\n[a]: /y\n</pre><p><a href=\"/u\">a</a></p>")]
    [InlineData("[a]: /u\\ \"t)\"\n\n[a]\n", "<p><a href=\"/u%5C\" title=\"t)\">a</a></p>")]
    [InlineData("- a\n\n  > <span>\n  c\n", "<ul><li><p>a</p><blockquote><span></blockquote><p>c</p></li></ul>")]
    [InlineData("- [a]: /u\n  \"t\"\n\n[a]\n", "<ul><li></li></ul><p><a href=\"/u\" title=\"t\">a</a></p>")]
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

    [Fact]
    public void Lazy_Quote_Text_In_A_List_Item_Keeps_Its_Source_Position() {
        MarkdownParseInfo result = MarkdownReader.ParseWithSyntaxTree("- a\n\n  > b\n    c\n", MarkdownLoadOptions.CreateCommonMarkProfile());

        MarkdownTextRun text = Assert.Single(result.Document.DescendantObjectsOfType<MarkdownTextRun>(), run => run.Text == "c");
        Assert.Equal((4, 5), (text.SourceSpan!.Value.StartLine, text.SourceSpan.Value.StartColumn));
    }

    [Fact]
    public void A_Heading_Directly_After_Item_Text_Keeps_Its_Source_Position() {
        MarkdownParseInfo result = MarkdownReader.ParseWithSyntaxTree("x\n\n- a\n  ## b\n", MarkdownLoadOptions.CreateCommonMarkProfile());

        HeadingBlock heading = Assert.Single(result.Document.DescendantObjectsOfType<HeadingBlock>());
        Assert.Equal((4, 3), (heading.SourceSpan!.Value.StartLine, heading.SourceSpan.Value.StartColumn!.Value));
        MarkdownTextRun text = Assert.Single(result.Document.DescendantObjectsOfType<MarkdownTextRun>(), run => run.Text == "b");
        Assert.Equal((4, 6), (text.SourceSpan!.Value.StartLine, text.SourceSpan.Value.StartColumn!.Value));
    }

    // Addresses are links in text, but not in code, link destinations or link labels.
    [Theory]
    [InlineData("Run `npm i @a/b` and `git@example.com` now\n", "<p>Run <code>npm i @a/b</code> and <code>git@example.com</code> now</p>")]
    [InlineData("See [a](https://example.com/b) and `<c>`\nor `https://d.example`\n", "<p>See <a href=\"https://example.com/b\">a</a> and <code>&lt;c&gt;</code> or <code>https://d.example</code></p>")]
    [InlineData("`a` me@example.com `b`\n", "<p><code>a</code> <a href=\"mailto:me@example.com\">me@example.com</a> <code>b</code></p>")]
    [InlineData("[a](/b) https://example.com\n", "<p><a href=\"/b\">a</a> <a href=\"https://example.com\">https://example.com</a></p>")]
    [InlineData("\\`<b\nc>`\n", "<p>`<b\nc>`</p>")]
    public void GitHub_Profile_Links_Addresses_Only_In_Text(string markdown, string html) {
        string expected = MarkdownSpecHtml.Normalize(html);

        Assert.Equal(expected, RenderGitHub(MarkdownDocument.Parse(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())));
        Assert.Equal(expected, RenderGitHub(ParseWithoutSyntaxTree(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())));
    }

    // Text of another format is written so that it is read as the same text, and without escapes it does not need.
    [Theory]
    [InlineData("a &lt; b and <tag> &copy; `code`", @"a \&lt; b and \<tag> \&copy; \`code\`")]
    [InlineData("~~a~~ H~2~O", @"\~\~a~~ H\~2~O")]
    [InlineData("1. first", @"1\. first")]
    [InlineData("- 5", @"\- 5")]
    [InlineData("<div>", @"\<div>")]
    [InlineData("AT&T, 5 < 6, a == b, C++, snake_case, (x), ~5", "AT&T, 5 < 6, a == b, C++, snake_case, (x), ~5")]
    [InlineData("https://example.com/a_b_c", "https://example.com/a_b_c")]
    public void Text_From_Word_And_Html_Is_Read_Back_As_The_Same_Text(string text, string markdown) {
        using var word = OfficeIMO.Word.WordDocument.Create();
        word.AddParagraph(text);
        string encoded = text.Replace("&", "&amp;").Replace("<", "&lt;");
        string[] written = {
            word.ToMarkdown().ToMarkdown(),
            OfficeIMO.Html.HtmlConversionDocument.Parse("<p>" + encoded + "</p>").ToMarkdown().ToMarkdown()
        };

        Assert.All(written, value => {
            Assert.Equal(markdown, value.Trim());
            MarkdownDocument read = MarkdownDocument.Parse(value, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile());
            Assert.Equal(text, InlinePlainText.Extract(Assert.IsType<ParagraphBlock>(Assert.Single(read.Blocks)).Inlines));
        });
    }

    private static UnorderedListBlock CreateItemWithHeading() {
        var item = ListItem.Text("a");
        item.AddNestedBlock(new HeadingBlock(2, "b"));
        return new UnorderedListBlock([item]);
    }

    // Content added in code is written so that it is read as the same content.
    public static TheoryData<string, IMarkdownBlock, string> ContentAddedInCode => new() {
        { "image text", new ParagraphBlock(new InlineSequence().Image("&copy; <b>", "/i.png")), "<p><img src=\"/i.png\" alt=\"&amp;copy; &lt;b&gt;\" /></p>" },
        { "image block text", new ImageBlock("/i.png", "&copy; <b>"), "<p><img src=\"/i.png\" alt=\"&amp;copy; &lt;b&gt;\" /></p>" },
        { "address in a label", new ParagraphBlock(new InlineSequence().Link("https://example.com/_name_", "/u")), "<p><a href=\"/u\">https://example.com/_name_</a></p>" },
        { "address in text", new ParagraphBlock(new InlineSequence().Text("https://example.com/__init__.py")), "<p><a href=\"https://example.com/__init__.py\">https://example.com/__init__.py</a></p>" },
        { "text that is no address", new ParagraphBlock(new InlineSequence().Text("s3://bucket/_name_/file https://_a_/b")), "<p>s3://bucket/_name_/file https://_a_/b</p>" },
        { "line ends in an item", new UnorderedListBlock([ListItem.Text("a\r# b\r\n# c")]), "<ul><li>a # b # c</li></ul>" },
        { "raw tag before text with a tag", new UnorderedListBlock([new ListItem(new InlineSequence { AutoSpacing = false }.AddRaw(new HtmlRawInline("<a id=\"x\">")).Text("a <tag").AddRaw(new HtmlRawInline("</a>")))]), "<ul><li><a id=\"x\">a &lt;tag</a></li></ul>" },
        { "heading in a tight item", CreateItemWithHeading(), "<ul><li>a<h2>b</h2></li></ul>" },
        { "empty first line", new ParagraphBlock(new InlineSequence().Text("\nhello")), "<p>hello</p>" },
        { "white first line", new ParagraphBlock(new InlineSequence().Text(" \nhello")), "<p>hello</p>" }
    };

    [Theory]
    [MemberData(nameof(ContentAddedInCode), DisableDiscoveryEnumeration = true)]
    public void Content_Added_In_Code_Is_Read_Back_As_The_Same_Content(string name, IMarkdownBlock block, string html) {
        var document = MarkdownDocument.Create();
        document.Add(block);

        string markdown = document.ToMarkdown();

        Assert.True(MarkdownSpecHtml.Normalize(html) == RenderGitHub(MarkdownDocument.Parse(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())), name + ": " + markdown);
    }

    // The writer does not know which profile reads the text, so an address is kept only when both make it a link.
    [Theory]
    [InlineData("https://example.com/a~_")]
    [InlineData("https://example.com/_name_/file")]
    [InlineData("www.example.com/_name_/file_.")]
    [InlineData("ftp://example.com/_name_/file", true)]
    [InlineData("(https://example.com/_name_/file)", true)]
    [InlineData("s3://bucket/_name_/file")]
    public void An_Address_In_Text_Reads_Back_As_The_Same_Text(string text, bool onlyDefault = false) {
        var document = MarkdownDocument.Create();
        document.Add(new ParagraphBlock(new InlineSequence().Text(text)));
        string markdown = document.ToMarkdown();

        foreach (var options in new[] { MarkdownLoadOptions.CreateOfficeIMOProfile(), MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile() }.Take(onlyDefault ? 1 : 2)) {
            var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(MarkdownDocument.Parse(markdown, options).Blocks));
            Assert.Equal(text, InlinePlainText.Extract(paragraph.Inlines));
        }
    }

    // What the reader accepted is written so that the same reader reads it again.
    [Theory]
    [InlineData("```math\n\n```\n")]
    [InlineData("a | b\n--|--\n\\, \\: \\% | c\n")]
    [InlineData("+48123456789 and https://example.com/\\_name\\_\n")]
    [InlineData("a~~!b~~c\n")]
    [InlineData("a@b.com{.foo}&copy;\n")]
    [InlineData("&copy;https://b.com{.foo} c\n")]
    [InlineData("&copy;https://b.com&copy; https://c.com&copy;\n")]
    [InlineData("<span title=\"`\"> `x`{.foo}</span>\n")]
    [InlineData("a ![&#94;a^^](/x) ![&#61;&#61;a===](/x)\n")]
    public void Reading_What_Was_Written_Gives_The_Same_Document(string markdown) {
        var withoutTags = MarkdownLoadOptions.CreateOfficeIMOProfile();
        withoutTags.InlineHtml = false;
        var withAttributes = MarkdownLoadOptions.CreateOfficeIMOProfile();
        withAttributes.GenericAttributes = true;
        foreach (var options in new[] { MarkdownLoadOptions.CreateCommonMarkProfile(), MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile(), MarkdownLoadOptions.CreateOfficeIMOProfile(), withoutTags, withAttributes }) {
            MarkdownDocument read = MarkdownDocument.Parse(markdown, options);

            string written = read.ToMarkdown();

            Assert.Equal(read.ToHtml(), MarkdownDocument.Parse(written, options).ToHtml());
            Assert.Equal(written, MarkdownDocument.Parse(written, options).ToMarkdown());
        }
    }

    // Emphasis marks do not work between a letter and punctuation, so tags are written there.
    [Fact]
    public void Emphasis_Beside_A_Letter_And_Punctuation_Is_Kept() {
        var document = MarkdownDocument.Create();
        document.Add(new ParagraphBlock(new InlineSequence { AutoSpacing = false }.Text("f").Bold("(x)").Text("y").Bold("z")));

        string markdown = document.ToMarkdown();

        Assert.Equal(@"f<strong>\(x)</strong>y**z**", markdown.Trim());
        Assert.Equal("<p>f<strong>(x)</strong>y<strong>z</strong></p>", RenderGitHub(MarkdownDocument.Parse(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())));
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
