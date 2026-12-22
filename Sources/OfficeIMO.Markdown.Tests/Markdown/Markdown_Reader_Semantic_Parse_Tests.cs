using System.Text.Json;
using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

public sealed class Markdown_Reader_Semantic_Parse_Tests {
    [Fact]
    public void LongParagraph_KeepsTextRunsOfAnyLengthAndPosition() {
        string shortRun = new string('a', 300);
        string longRun = new string('b', 5_000);
        string markdown = string.Concat(Enumerable.Repeat(shortRun + " *mid* ", 1_800)) + longRun + " *end* tail";

        MarkdownDocument document = MarkdownReader.Parse(markdown);

        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(document.Blocks));
        List<string> runs = paragraph.Inlines.Nodes.OfType<MarkdownTextRun>().Select(static run => run.Text).ToList();
        Assert.Equal(1_802, runs.Count);
        Assert.Equal(shortRun + " ", runs[0]);
        Assert.All(runs.Skip(1).Take(1_799), run => Assert.Equal(" " + shortRun + " ", run));
        Assert.Equal(" " + longRun + " ", runs[1_800]);
        Assert.Equal(" tail", runs[1_801]);
    }

    [Fact]
    public void ParseSemantic_CommonMark_Flat_Inline_Tokens_Match_SourceBacked_Contract() {
        const string markdown =
            "Paragraph with **strong**, _emphasis_, `code`, [link](https://example.com), and ![image](https://example.com/a.png).\n";
        var options = MarkdownLoadOptions.CreateCommonMarkProfile();

        var semanticDocument = MarkdownReader.ParseSemantic(markdown, options);
        var sourceBackedDocument = MarkdownReader.ParseWithSyntaxTree(markdown, options).Document;
        var htmlOptions = CommonMarkHtmlComparison.CreatePlainHtmlOptions();
        string semanticHtml = semanticDocument.ToHtml(htmlOptions);
        string sourceBackedHtml = sourceBackedDocument.ToHtml(htmlOptions);
        string markdigHtml = Markdig.Markdown.ToHtml(markdown);

        Assert.Equal(
            CommonMarkHtmlComparison.Normalize(markdigHtml),
            CommonMarkHtmlComparison.Normalize(semanticHtml));
        Assert.Equal(sourceBackedHtml, semanticHtml);
        Assert.Equal(sourceBackedDocument.ToMarkdown(), semanticDocument.ToMarkdown());
        Assert.Single(semanticDocument.DescendantObjectsOfType<BoldSequenceInline>());
        Assert.Single(semanticDocument.DescendantObjectsOfType<ItalicSequenceInline>());
        Assert.Single(semanticDocument.DescendantObjectsOfType<CodeSpanInline>());
        var link = Assert.Single(semanticDocument.DescendantObjectsOfType<LinkInline>());
        Assert.NotNull(link.LabelInlines);
        Assert.Single(semanticDocument.DescendantObjectsOfType<ImageInline>());
        MarkdownInvariantAssert.SemanticTreeIsWellFormed(semanticDocument);
    }

    [Theory]
    [InlineData("Signal **Healthy baseline exists now** ->**Why it matters:**missing coverage ->**Next action:**review defaults.")]
    [InlineData("Signal **Catalog count includes hidden rules -> **Why it matters:**rules drift ->**Next action:**compare inventories.**")]
    [InlineData("First **strong** segment, then literal **unfinished markers:**remain visible.")]
    [InlineData("Następny krok: **`ad_domain_controller_facts`**")]
    public void ParseSemantic_CommonMark_MalformedAndNestedStrong_Matches_SourceBacked_Contract(string markdown) {
        var options = MarkdownLoadOptions.CreateCommonMarkProfile();

        var semanticDocument = MarkdownReader.ParseSemantic(markdown, options);
        var sourceBackedDocument = MarkdownReader.ParseWithSyntaxTree(markdown, options).Document;
        var htmlOptions = CommonMarkHtmlComparison.CreatePlainHtmlOptions();
        string semanticHtml = semanticDocument.ToHtml(htmlOptions);
        string sourceBackedHtml = sourceBackedDocument.ToHtml(htmlOptions);

        Assert.Equal(
            CommonMarkHtmlComparison.Normalize(Markdig.Markdown.ToHtml(markdown)),
            CommonMarkHtmlComparison.Normalize(semanticHtml));
        Assert.Equal(sourceBackedHtml, semanticHtml);
        Assert.Equal(sourceBackedDocument.ToMarkdown(), semanticDocument.ToMarkdown());
        MarkdownInvariantAssert.SemanticTreeIsWellFormed(semanticDocument);
    }

    [Theory]
    [InlineData("> [!NOTE] Timeline with *emphasis*\n> and a second line.")]
    [InlineData("[^ref]: Nested footnote body with `code` & more")]
    [InlineData("Caf\u00e9 & \"quotes\" 'here' with **strong** text, a <b>tag</b> and [link](https://example.com/a%20b) z\u0105\u017c\u00f3\u0142\u0107.")]
    public void ParseSemantic_CommonMark_Text_Runs_Match_SourceBacked_Contract(string markdown) {
        var options = MarkdownLoadOptions.CreateCommonMarkProfile();

        var semanticDocument = MarkdownReader.ParseSemantic(markdown, options);
        var sourceBackedDocument = MarkdownReader.ParseWithSyntaxTree(markdown, options).Document;

        foreach (bool escapeNonAscii in new[] { true, false }) {
            var htmlOptions = CommonMarkHtmlComparison.CreatePlainHtmlOptions();
            htmlOptions.EscapeNonAsciiText = escapeNonAscii;
            string semanticHtml = semanticDocument.ToHtml(htmlOptions);
            Assert.Equal(sourceBackedDocument.ToHtml(htmlOptions), semanticHtml);
            if (escapeNonAscii) {
                Assert.Equal(
                    CommonMarkHtmlComparison.Normalize(System.Net.WebUtility.HtmlDecode(Markdig.Markdown.ToHtml(markdown))),
                    CommonMarkHtmlComparison.Normalize(System.Net.WebUtility.HtmlDecode(semanticHtml)));
            }
        }

        // Reading Text copies a sliced run, so the runs are compared after rendering has written their slices.
        Assert.Equal(
            sourceBackedDocument.DescendantObjectsOfType<MarkdownTextRun>().Select(run => run.Text),
            semanticDocument.DescendantObjectsOfType<MarkdownTextRun>().Select(run => run.Text));
        Assert.Equal(sourceBackedDocument.ToMarkdown(), semanticDocument.ToMarkdown());
        MarkdownInvariantAssert.SemanticTreeIsWellFormed(semanticDocument);
    }

    [Fact]
    public void ParseWithSyntaxTree_SingleLine_List_FastPath_Preserves_Inline_SourceSlices() {
        const string markdown = "- prefix **bold 中** and [link](https://example.com).\n";
        var result = MarkdownReader.ParseWithSyntaxTree(
            markdown,
            MarkdownLoadOptions.CreateCommonMarkProfile());

        var strong = Assert.Single(
            result.FinalSyntaxTree.DescendantsAndSelf(),
            node => node.Kind == MarkdownSyntaxKind.InlineStrong);
        var target = Assert.Single(
            result.FinalSyntaxTree.DescendantsAndSelf(),
            node => node.Kind == MarkdownSyntaxKind.InlineLinkTarget);

        Assert.True(result.TryCreateSourceSlice(strong, out var strongSlice));
        Assert.Equal("**bold 中**", strongSlice.Text);
        Assert.True(result.TryCreateSourceSlice(target, out var targetSlice));
        Assert.Equal("https://example.com", targetSlice.Text);
    }

    [Fact]
    public void Parse_CommonMark_NoTransforms_Reuses_Equivalent_Captured_Syntax() {
        const string markdown =
            "- first **strong** item\n" +
            "  - nested [link](https://example.com)\n\n" +
            "  trailing paragraph\n" +
            "- second `code` item\n";
        var options = MarkdownLoadOptions.CreateCommonMarkProfile();

        var document = MarkdownDocument.Parse(markdown, options);
        var explicitSyntax = MarkdownReader.ParseWithSyntaxTree(markdown, options);
        var attached = Assert.IsType<MarkdownParseInfo>(document.AttachedParseResult);

        Assert.Same(attached.SyntaxTree, attached.FinalSyntaxTree);
        Assert.Equal(explicitSyntax.Document.ToMarkdown(), document.ToMarkdown());
        Assert.Equal(explicitSyntax.Document.ToHtml(), document.ToHtml());
        Assert.Equal(
            explicitSyntax.FinalSyntaxTree.DescendantsAndSelf().Select(NodeSignature),
            attached.FinalSyntaxTree.DescendantsAndSelf().Select(NodeSignature));
        MarkdownInvariantAssert.SemanticTreeIsWellFormed(document);
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(attached.FinalSyntaxTree);
    }

    [Fact]
    public void Parse_CommonMark_NestedLists_Matches_SourceBacked_Contract() {
        const string markdown =
            "# Checklist\r\n" +
            "\r\n" +
            "- Check **status** and a [runbook](https://example.com/runbook).\r\n" +
            "  - Evidence `01-01` is present.\r\n" +
            "  - Nested note:\r\n" +
            "    - [ ] capture result\r\n" +
            "    - [x] preserve text\r\n" +
            "- Continue with the next check.\r\n";
        var options = MarkdownLoadOptions.CreateCommonMarkProfile();

        var semanticDocument = MarkdownReader.ParseSemantic(markdown, options);
        var sourceBacked = MarkdownReader.ParseWithSyntaxTree(markdown, options);

        Assert.Equal(sourceBacked.Document.ToHtml(), semanticDocument.ToHtml());
        Assert.Equal(sourceBacked.Document.ToMarkdown(), semanticDocument.ToMarkdown());
        Assert.Contains("[ ] capture result", semanticDocument.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("[x] preserve text", semanticDocument.ToHtml(), StringComparison.Ordinal);
        var link = Assert.Single(semanticDocument.DescendantObjectsOfType<LinkInline>());
        Assert.NotNull(link.LabelInlines);
        Assert.Same(link, link.LabelInlines!.Parent);
        Assert.Same(semanticDocument, link.LabelInlines.Document);
        MarkdownInvariantAssert.SemanticTreeIsWellFormed(semanticDocument);
        MarkdownInvariantAssert.SemanticTreeIsWellFormed(sourceBacked.Document);
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(sourceBacked.FinalSyntaxTree);
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(sourceBacked);
    }

    [Theory]
    [InlineData("\n")]
    [InlineData("\r\n")]
    [InlineData("\r")]
    public void Parse_CommonMark_LineEndings_Render_Equivalently(string lineEnding) {
        string markdown = string.Join(lineEnding, new[] {
            "# Header",
            string.Empty,
            "- first **strong** item",
            "  - nested [link](https://example.com)",
            "- second `code` item",
            string.Empty
        });
        var options = MarkdownLoadOptions.CreateCommonMarkProfile();

        var semanticDocument = MarkdownReader.ParseSemantic(markdown, options);
        var sourceBacked = MarkdownReader.ParseWithSyntaxTree(markdown, options);

        Assert.Equal(sourceBacked.Document.ToHtml(), semanticDocument.ToHtml());
        Assert.Equal(sourceBacked.Document.ToMarkdown(), semanticDocument.ToMarkdown());
        MarkdownInvariantAssert.SemanticTreeIsWellFormed(semanticDocument);
    }

    [Fact]
    public void Parse_CommonMark_Official_Corpus_Matches_SourceBacked_Rendering() {
        string path = Path.Combine(
            AppContext.BaseDirectory,
            "..", "..", "..",
            "Markdown",
            "Fixtures",
            "CommonMark",
            "commonmark-0.31.2-spec.json");
        var examples = JsonSerializer.Deserialize<List<CommonMarkSpecExample>>(
            File.ReadAllText(path),
            new JsonSerializerOptions { PropertyNameCaseInsensitive = true });

        Assert.NotNull(examples);
        Assert.NotEmpty(examples!);
        foreach (var example in examples!) {
            var options = MarkdownLoadOptions.CreateCommonMarkProfile();
            var semanticDocument = MarkdownReader.ParseSemantic(example.Markdown, options);
            var sourceBackedDocument = MarkdownReader.ParseWithSyntaxTree(example.Markdown, options).Document;

            // Exact output: converters rely on a semantic parse rendering what the default parse renders.
            Assert.True(
                string.Equals(sourceBackedDocument.ToHtml(), semanticDocument.ToHtml(), StringComparison.Ordinal),
                $"CommonMark example {example.Example} ({example.Section}) produced different HTML. " +
                $"Source-backed: {Escape(sourceBackedDocument.ToHtml())}; semantic: {Escape(semanticDocument.ToHtml())}.");
            MarkdownInvariantAssert.SemanticTreeIsWellFormed(semanticDocument);
        }
    }

    // Converters parse without the syntax tree when nothing reads it, so the semantic document
    // has to render the same HTML and keep the same text runs as the default parse.
    [Theory]
    [InlineData("| a |\n| --- |\n| ok <br> sure |\n", ReaderSetup.Default)]
    [InlineData("Validate the COSE_Sign1 claim and the CIE L* ladder.\n", ReaderSetup.Default)]
    [InlineData("**foo **bar baz**\n", ReaderSetup.Default)]
    [InlineData("- Overall health **\u2705****Healthy**\n", ReaderSetup.Default)]
    [InlineData("  1.  A paragraph\n    with two lines.\n", ReaderSetup.Default)]
    [InlineData("<http://foo.bar.baz>\n", ReaderSetup.CommonMarkWithoutInlineHtml)]
    [InlineData("[link](<foo\nbar>)\n", ReaderSetup.CommonMarkWithoutInlineHtml)]
    [InlineData("Term\n:   Definition\n", ReaderSetup.Default)]
    [InlineData("Term: First paragraph\n  continued\n\n  Second paragraph\n\nOther: Value\n", ReaderSetup.Default)]
    [InlineData("Term\n:   First\nlazy title\n{.note}\n", ReaderSetup.Extended)]
    [InlineData("> Term: def\n> hello\n", ReaderSetup.Default)]
    [InlineData("a\n\tb\n\n<div>\n\t<p>x</p>\n</div>\n", ReaderSetup.Default)]
    [InlineData("*[HTML]:   \n\nHTML\n", ReaderSetup.Extended)]
    public void Parse_WithoutSyntaxTree_Matches_SourceBacked_Html_Runs_And_Markdown(string markdown, ReaderSetup setup) {
        var sourceBackedOptions = CreateOptions(setup);
        sourceBackedOptions.CaptureSyntaxTree = true;
        var sourceBacked = MarkdownDocument.Parse(markdown, sourceBackedOptions);
        var semanticOptions = CreateOptions(setup);
        semanticOptions.CaptureSyntaxTree = false;
        var semantic = MarkdownDocument.Parse(markdown, semanticOptions);

        Assert.Equal(sourceBacked.ToHtml(), semantic.ToHtml());
        Assert.Equal(InlineSignature(sourceBacked), InlineSignature(semantic));
        Assert.Equal(sourceBacked.ToMarkdown(), semantic.ToMarkdown());
    }

    public enum ReaderSetup {
        Default,
        // MarkdownRenderer reads with inline HTML off, which sends angle brackets down other paths.
        CommonMarkWithoutInlineHtml,
        Extended
    }

    private static MarkdownLoadOptions CreateOptions(ReaderSetup setup) {
        switch (setup) {
            case ReaderSetup.CommonMarkWithoutInlineHtml:
                var commonMark = MarkdownLoadOptions.CreateCommonMarkProfile();
                commonMark.InlineHtml = false;
                return commonMark;
            case ReaderSetup.Extended:
                return new MarkdownLoadOptions { Abbreviations = true, GenericAttributes = true };
            default:
                return new MarkdownLoadOptions();
        }
    }

    private static IEnumerable<string> InlineSignature(MarkdownDocument document) =>
        document.DescendantObjectsOfType<MarkdownInline>()
            .Select(inline => inline.GetType().Name + (inline is MarkdownTextRun run ? ":" + run.Text : string.Empty));

    [Fact]
    public void ParseSemantic_Does_Not_Capture_Public_Source_Spans() {
        const string markdown =
            "# Heading #\n\n" +
            "> quoted\n\n" +
            "---\n\n" +
            "[^note]: footnote body\n";

        var semanticDocument = MarkdownReader.ParseSemantic(markdown);
        var sourceBackedDocument = MarkdownReader.ParseWithSyntaxTree(markdown).Document;

        var semanticHeading = Assert.Single(semanticDocument.DescendantObjectsOfType<HeadingBlock>());
        Assert.Null(semanticHeading.LevelSourceSpan);
        Assert.Null(semanticHeading.TextSourceSpan);
        Assert.Null(semanticHeading.OpeningMarkerSourceSpan);
        Assert.Null(semanticHeading.ClosingMarkerSourceSpan);

        Assert.Null(Assert.Single(semanticDocument.DescendantObjectsOfType<HorizontalRuleBlock>()).MarkerSourceSpan);
        Assert.Empty(Assert.Single(semanticDocument.DescendantObjectsOfType<QuoteBlock>()).MarkerSourceSpans);

        var semanticFootnote = Assert.Single(semanticDocument.DescendantObjectsOfType<FootnoteDefinitionBlock>());
        Assert.Null(semanticFootnote.OpeningMarkerSourceSpan);
        Assert.Null(semanticFootnote.LabelSourceSpan);
        Assert.Null(semanticFootnote.SeparatorMarkerSourceSpan);

        Assert.NotNull(Assert.Single(sourceBackedDocument.DescendantObjectsOfType<HeadingBlock>()).OpeningMarkerSourceSpan);
        Assert.NotNull(Assert.Single(sourceBackedDocument.DescendantObjectsOfType<HorizontalRuleBlock>()).MarkerSourceSpan);
        Assert.NotEmpty(Assert.Single(sourceBackedDocument.DescendantObjectsOfType<QuoteBlock>()).MarkerSourceSpans);
        Assert.NotNull(Assert.Single(sourceBackedDocument.DescendantObjectsOfType<FootnoteDefinitionBlock>()).OpeningMarkerSourceSpan);
    }

    [Fact]
    public void ParseSemantic_Preserves_Tabs_Inside_Fenced_Code() {
        const string markdown = "```text\n\ta\tb\n```\n";

        var semanticDocument = MarkdownReader.ParseSemantic(markdown);
        var sourceBackedDocument = MarkdownDocument.Parse(markdown);

        Assert.Equal("\ta\tb", Assert.Single(semanticDocument.DescendantObjectsOfType<CodeBlock>()).Content);
        Assert.Equal(
            Assert.Single(sourceBackedDocument.DescendantObjectsOfType<CodeBlock>()).Content,
            Assert.Single(semanticDocument.DescendantObjectsOfType<CodeBlock>()).Content);
    }

    [Fact]
    public void ObjectTreeBinder_Binds_All_Child_Contracts_On_Custom_Inline() {
        var nestedInlines = new InlineSequence().Text("inline child");
        var blockChild = new ParagraphBlock(new InlineSequence().Text("block child"));
        var custom = new CompositeContainerInline(nestedInlines, blockChild);
        var document = MarkdownDocument.Create();
        document.Add(new ParagraphBlock(new InlineSequence().AddRaw(custom)));

        Assert.Same(custom, nestedInlines.Parent);
        Assert.Same(custom, blockChild.Parent);
        Assert.Same(document, nestedInlines.Document);
        Assert.Same(document, blockChild.Document);
        Assert.Equal(0, nestedInlines.IndexInParent);
        Assert.Equal(1, blockChild.IndexInParent);
        Assert.Same(blockChild, nestedInlines.NextSibling);
        Assert.Same(nestedInlines, blockChild.PreviousSibling);
    }

    private static string Escape(string value) => value.Replace("\r", "\\r").Replace("\n", "\\n");

    private static string NodeSignature(MarkdownSyntaxNode node) =>
        node.Kind + "|" + node.SourceSpan?.ToString() + "|" + node.Literal;

    private sealed class CompositeContainerInline : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline,
        IInlineContainerMarkdownInline, IChildMarkdownBlockContainer {
        public CompositeContainerInline(InlineSequence nestedInlines, IMarkdownBlock blockChild) {
            NestedInlines = nestedInlines;
            ChildBlocks = new[] { blockChild };
        }

        public InlineSequence NestedInlines { get; }
        public IReadOnlyList<IMarkdownBlock> ChildBlocks { get; }

        InlineSequence? IInlineContainerMarkdownInline.NestedInlines => NestedInlines;
        string IRenderableMarkdownInline.RenderMarkdown() => NestedInlines.RenderMarkdown();
        string IRenderableMarkdownInline.RenderHtml() => NestedInlines.RenderHtml();
        void IPlainTextMarkdownInline.AppendPlainText(StringBuilder builder) =>
            InlinePlainText.AppendPlainText(builder, NestedInlines);
    }

    [Fact]
    public void Siblings_Follow_Blocks_Inserted_And_Removed_After_Parsing() {
        var quote = Assert.IsType<QuoteBlock>(Assert.Single(MarkdownDocument.Parse("> A\n>\n> B\n>\n> C\n").Blocks));
        var first = (MarkdownObject)quote.ChildBlocks[0];
        var second = (MarkdownObject)quote.ChildBlocks[1];
        var third = (MarkdownObject)quote.ChildBlocks[2];
        Assert.Null(first.PreviousSibling);

        IMarkdownBlock inserted = quote.AddChildBlock(new ParagraphBlock(new InlineSequence().Text("X")), 0);

        Assert.Same(inserted, first.PreviousSibling);
        Assert.Same(first, ((MarkdownObject)inserted).NextSibling);
        Assert.Equal(new int?[] { 1, 2, 3 }, new[] { first.IndexInParent, second.IndexInParent, third.IndexInParent });
        Assert.Same(second, first.NextSibling);

        quote.RemoveChildBlock(inserted);
        Assert.Null(((MarkdownObject)inserted).Parent);
        quote.RemoveChildBlock(quote.ChildBlocks[0]);

        Assert.Null(second.PreviousSibling);
        Assert.Same(third, second.NextSibling);
        Assert.Null(third.NextSibling);

        IMarkdownBlock appended = quote.AddChildBlock(new ParagraphBlock(new InlineSequence().Text("Y")));
        Assert.Same(appended, third.NextSibling);
    }

    [Fact]
    public void Blocks_Added_Inside_Themselves_Do_Not_Change_Their_Place() {
        var outer = new QuoteBlock();
        var document = MarkdownDocument.Create();
        document.Add(outer);
        var inner = new QuoteBlock();
        outer.AddChildBlock(inner);

        inner.AddChildBlock(outer);
        inner.AddChildBlock(new ParagraphBlock(new InlineSequence().Text("text")), 0);
        outer.AddChildBlock(outer);

        Assert.Same(document, outer.Parent);
        Assert.Same(outer, inner.Parent);
        Assert.Same(document, inner.Document);
    }

    [Fact]
    public void Equal_Blocks_In_An_Added_Container_Are_Each_Placed() {
        var document = MarkdownDocument.Create();
        var outer = new QuoteBlock();
        document.Add(outer);
        var first = new EqualBlock();
        var second = new EqualBlock();
        var added = new QuoteBlock();
        added.AddChildBlock(first);
        added.AddChildBlock(second);
        var holder = new DetailsBlock(null, new IMarkdownBlock[] { new EqualBlock(), new EqualBlock() });
        added.AddChildBlock(holder);

        outer.AddChildBlock(added);

        Assert.All(added.ChildObjects.Concat(holder.ChildObjects), child => Assert.Same(document, child.Document));
        Assert.Equal(new int?[] { 0, 1 }, holder.ChildObjects.Select(static child => child.IndexInParent));
    }

    [Fact]
    public void Removing_A_Block_Takes_Out_That_Block_And_Not_An_Equal_One() {
        var quote = new QuoteBlock();
        MarkdownDocument.Create().Add(quote);
        var first = new EqualBlock();
        var second = new EqualBlock();
        quote.AddChildBlock(first);
        quote.AddChildBlock(second);

        Assert.True(quote.RemoveChildBlock(second));
        Assert.False(quote.RemoveChildBlock(new EqualBlock()));

        Assert.Same(first, Assert.Single(quote.ChildBlocks));
        Assert.Same(quote, first.Parent);
        Assert.Null(second.Parent);

        var item = new ListItem(new InlineSequence().Text("item"));
        item.AddNestedBlock(first);
        item.AddNestedBlock(second);
        Assert.True(item.RemoveNestedBlock(second));
        Assert.Same(first, Assert.Single(item.NestedBlocks));
    }

    [Fact]
    public void Changing_The_Summary_Moves_The_Blocks_After_It() {
        var details = new DetailsBlock();
        var document = MarkdownDocument.Create();
        document.Add(details);
        var first = new ParagraphBlock(new InlineSequence().Text("A"));
        details.AddChildBlock(first);
        var summary = new SummaryBlock("Title");

        details.Summary = summary;
        var second = new ParagraphBlock(new InlineSequence().Text("B"));
        details.AddChildBlock(second);

        Assert.Equal(new int?[] { 0, 1, 2 }, details.ChildObjects.Select(static child => child.IndexInParent));
        Assert.Same(document, summary.Inlines.Document);
        Assert.Same(summary, first.PreviousSibling);

        details.Summary = null;

        Assert.Null(summary.Parent);
        Assert.Equal(new int?[] { 0, 1 }, details.ChildObjects.Select(static child => child.IndexInParent));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Siblings_Skip_Blocks_Outside_The_Object_Tree(bool summary) {
        var details = new DetailsBlock(summary ? new SummaryBlock("Title") : null);
        MarkdownDocument.Create().Add(details);
        details.AddChildBlock(new MarkdownParagraph("outside"));
        for (int i = 0; i < 3; i++) {
            details.AddChildBlock(new ParagraphBlock(new InlineSequence().Text("text")));
            details.AddChildBlock(new MarkdownParagraph("outside"));
        }
        AssertSiblings();

        details.RemoveChildBlock(details.ChildBlocks[0]);
        AssertSiblings();

        details.AddChildBlock(new MarkdownParagraph("outside"), 2);
        details.AddChildBlock(new ParagraphBlock(new InlineSequence().Text("inserted")), 3);
        AssertSiblings();

        void AssertSiblings() {
            IReadOnlyList<MarkdownObject> children = details.ChildObjects;
            for (int i = 0; i < children.Count; i++) {
                Assert.Same(i == 0 ? null : children[i - 1], children[i].PreviousSibling);
                Assert.Same(i == children.Count - 1 ? null : children[i + 1], children[i].NextSibling);
            }
        }
    }

    private sealed class EqualBlock : MarkdownBlock, IMarkdownBlock {
        public override bool Equals(object? obj) => obj is EqualBlock;
        public override int GetHashCode() => 1;
        string IMarkdownBlock.RenderMarkdown() => "x";
        string IMarkdownBlock.RenderHtml() => "x";
    }

    [Fact]
    public void Siblings_In_A_Definition_List_Follow_Its_Terms_And_Definitions() {
        var options = new MarkdownLoadOptions { DefinitionLists = true };
        var list = Assert.Single(MarkdownDocument.Parse("Term\n:   First\n:   Second\n", options).Blocks.OfType<DefinitionListBlock>());
        IReadOnlyList<MarkdownObject> children = list.Groups[0].ChildObjects;
        Assert.Equal(3, children.Count);

        for (int i = 0; i < children.Count; i++) {
            Assert.Same(i == 0 ? null : children[i - 1], children[i].PreviousSibling);
            Assert.Same(i == children.Count - 1 ? null : children[i + 1], children[i].NextSibling);
        }
    }

    [Fact]
    public void Siblings_In_A_List_Item_Follow_Its_Paragraphs_And_Nested_Blocks() {
        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(MarkdownDocument.Parse("- A\n\n  B\n\n  C\n\n  - D\n").Blocks));
        IReadOnlyList<MarkdownObject> children = list.Items[0].ChildObjects;
        Assert.Equal(4, children.Count);

        for (int i = 0; i < children.Count; i++) {
            Assert.Same(i == 0 ? null : children[i - 1], children[i].PreviousSibling);
            Assert.Same(i == children.Count - 1 ? null : children[i + 1], children[i].NextSibling);
        }
    }
}
