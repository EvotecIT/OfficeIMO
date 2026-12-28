using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

public class Markdown_Math_Tests {
    private const string Source = "Energy $E = mc^2$ and $$\\sum_i x_i$$ cost $5 and $10.\n\n$$\n\\frac{a}{b}\n$$\n\n```math\n\\sqrt{x}\n```";

    [Fact]
    public void Math_Delimiters_Stay_Text_Unless_The_Profile_Is_Enabled() {
        var document = MarkdownDocument.Parse(Source);

        Assert.DoesNotContain(document.Blocks, block => block is MathBlock || block is SemanticFencedBlock);
        Assert.DoesNotContain(((ParagraphBlock)document.Blocks[0]).Inlines.Nodes, inline => inline is MathInline);
    }

    [Fact]
    public void Math_Profile_Produces_Math_Nodes_With_Source_Spans() {
        var options = new MarkdownLoadOptions { Math = true };
        var result = MarkdownReader.ParseWithSyntaxTree(Source, options);
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(result.FinalSyntaxTree);
        var document = result.Document;

        var paragraph = Assert.IsType<ParagraphBlock>(document.Blocks[0]);
        var math = paragraph.Inlines.Nodes.OfType<MathInline>().ToArray();
        Assert.Equal(2, math.Length);
        Assert.Equal("E = mc^2", math[0].Source);
        Assert.False(math[0].IsDisplay);
        Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 16), StripOffsets(math[0].ContentSourceSpan));
        Assert.Equal("\\sum_i x_i", math[1].Source);
        Assert.True(math[1].IsDisplay);
        Assert.Contains("cost $5 and $10.", paragraph.Inlines.RenderMarkdown());

        var display = Assert.IsType<MathBlock>(document.Blocks[1]);
        Assert.Equal("\\frac{a}{b}", display.Content);
        Assert.Equal(new MarkdownSourceSpan(4, 1, 4, 11), StripOffsets(display.ContentSourceSpan));
        Assert.Equal(3, display.OpeningDelimiterSourceSpan!.Value.StartLine);
        Assert.Equal(5, display.ClosingDelimiterSourceSpan!.Value.StartLine);

        var fence = Assert.IsType<SemanticFencedBlock>(document.Blocks[2]);
        Assert.Equal("math", fence.SemanticKind);
        Assert.Equal("\\sqrt{x}", fence.Content);

        Assert.Contains(result.FinalSyntaxTree.Descendants(), node => node.Kind == MarkdownSyntaxKind.InlineMath);
        Assert.Contains(result.FinalSyntaxTree.Descendants(), node => node.Kind == MarkdownSyntaxKind.MathBlock);
    }

    [Fact]
    public void Math_Profile_Writes_Markdown_That_Reparses_To_The_Same_Math() {
        var options = new MarkdownLoadOptions { Math = true };
        var document = MarkdownDocument.Parse(Source, options);

        string written = document.ToMarkdown();
        var reparsed = MarkdownDocument.Parse(written, new MarkdownLoadOptions { Math = true });

        Assert.Equal(Describe(document), Describe(reparsed));
        Assert.Contains("$$\n\\frac{a}{b}\n$$", written.Replace("\r\n", "\n"));
    }

    [Fact]
    public void Math_Writer_Trims_Edge_Spaces_So_Projected_Inline_Math_Reparses() {
        var document = MarkdownDocument.Create();
        var paragraph = new ParagraphBlock(new InlineSequence());
        paragraph.Inlines.AddRaw(new MathInline(" x^2 "));
        document.Add(paragraph);

        var reparsed = MarkdownDocument.Parse(document.ToMarkdown(), new MarkdownLoadOptions { Math = true });

        Assert.Equal("x^2", Assert.Single(((ParagraphBlock)reparsed.Blocks[0]).Inlines.Nodes.OfType<MathInline>()).Source);
    }

    [Fact]
    public void Math_Writer_Keeps_A_Trailing_Control_Space_So_Inline_Math_Reparses() {
        var document = MarkdownDocument.Create();
        var paragraph = new ParagraphBlock(new InlineSequence());
        paragraph.Inlines.AddRaw(new MathInline(@"x\ "));
        document.Add(paragraph);

        var reparsed = MarkdownDocument.Parse(document.ToMarkdown(), new MarkdownLoadOptions { Math = true });

        Assert.Equal(@"x\ {}", Assert.Single(((ParagraphBlock)reparsed.Blocks[0]).Inlines.Nodes.OfType<MathInline>()).Source);
    }

    [Fact]
    public void Math_Environments_Without_Dollars_Are_Display_Math() {
        const string source = "Text\n\n\\begin{equation}\nE = mc^2\n\\end{equation}\n\n\\begin{align*}a&=b\\\\c&=d\\end{align*}\n\n\\begin{itemize}\nx\n\\end{itemize}";
        var document = MarkdownDocument.Parse(source, new MarkdownLoadOptions { Math = true });

        MathBlock[] math = document.Blocks.OfType<MathBlock>().ToArray();
        Assert.Equal(new[] { "\\begin{equation}\nE = mc^2\n\\end{equation}", "\\begin{align*}a&=b\\\\c&=d\\end{align*}" },
            math.Select(block => block.Content.Replace("\r\n", "\n")));
        Assert.StartsWith(source.Substring(0, source.IndexOf("\\begin{itemize}", StringComparison.Ordinal)), document.ToMarkdown().Replace("\r\n", "\n"), StringComparison.Ordinal);
        Assert.DoesNotContain(MarkdownDocument.Parse(source).Blocks, block => block is MathBlock);
    }

    [Fact]
    public void Math_Environment_Ends_Before_The_Next_One_Of_Its_Name() {
        const string source = "\\begin{equation}\n# Heading\n  \\begin{equation}\n  x\n  \\end{equation}  \n";
        var document = MarkdownDocument.Parse(source, new MarkdownLoadOptions { Math = true });

        Assert.Equal(new[] { typeof(ParagraphBlock), typeof(HeadingBlock), typeof(MathBlock) }, document.Blocks.Select(block => block.GetType()));
        Assert.Equal("\\begin{equation}\nx\n\\end{equation}", Assert.IsType<MathBlock>(document.Blocks[2]).Content);
        Assert.DoesNotContain(MarkdownDocument.Parse("\\begin{equation**}\nx\n\\end{equation**}", new MarkdownLoadOptions { Math = true }).Blocks, block => block is MathBlock);
    }

    [Theory]
    [InlineData("x % \\end{equation}\n+ y \\end{equation}", true)]
    [InlineData("50\\% \\end{equation}", true)]
    [InlineData("x\\end{equation} % note", true)]
    [InlineData("x\\end{equation} y % note", false)]
    [InlineData("x \\\\end{equation}", false)]
    [InlineData("a\\end{equation}\\begin{equation}b\\end{equation}", false)]
    public void Math_Environment_Ends_At_The_First_Closing_Command_Outside_A_Comment(string body, bool math) {
        string source = "\\begin{equation}" + body;
        var document = MarkdownDocument.Parse(source, new MarkdownLoadOptions { Math = true });

        Assert.Equal(math, document.Blocks.Count == 1 && document.Blocks[0] is MathBlock block && block.Content == source);
        Assert.Equal(math, MathBlock.IsDisplayEnvironment(source));
    }

    [Fact]
    public void Math_Environments_Reach_The_Browser_Math_Setup_With_Display_Math() {
        string Shell(bool display) => MarkdownRenderer.MarkdownRenderer.BuildShellHtml("Math", new MarkdownRenderer.MarkdownRendererOptions {
            Math = { EnableBracketDisplay = display }
        });

        Assert.Contains("left: `\\\\begin{${name}${star}}`", Shell(true), StringComparison.Ordinal);
        Assert.DoesNotContain("\\\\begin{", Shell(false), StringComparison.Ordinal);
    }

    [Fact]
    public void Math_Environment_Source_Span_Excludes_The_White_Space_Around_It() {
        // The space that ends the second line belongs to the command before it.
        const string source = "  \\begin{equation}\n  x\\ \n  \\end{equation}  \n";
        var document = MarkdownReader.ParseWithSyntaxTree(source, new MarkdownLoadOptions { Math = true }).Document;

        MarkdownSourceSpan span = Assert.IsType<MathBlock>(Assert.Single(document.Blocks)).ContentSourceSpan!.Value;
        Assert.Equal(new MarkdownSourceSpan(1, 3, 3, 16), StripOffsets(span));
        Assert.Equal(source.Trim(), source.Substring(span.StartOffset!.Value, span.EndOffset!.Value - span.StartOffset.Value + 1));
    }

    [Theory]
    [InlineData("Pay $5 and $10 today.")]
    [InlineData("A lone $ sign.")]
    [InlineData("Escaped \\$x\\$ stays text.")]
    [InlineData("Code `$x$` stays code.")]
    public void Math_Profile_Leaves_Non_Math_Dollars_Alone(string markdown) {
        var document = MarkdownDocument.Parse(markdown, new MarkdownLoadOptions { Math = true });

        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(document.Blocks));
        Assert.DoesNotContain(paragraph.Inlines.Nodes, inline => inline is MathInline);
    }

    private static string Describe(MarkdownDocument document) =>
        string.Join("|", document.DescendantsAndSelf().SelectMany(block => block switch {
            ParagraphBlock paragraph => paragraph.Inlines.Nodes.OfType<MathInline>().Select(inline => "inline:" + inline.IsDisplay + ":" + inline.Source),
            MathBlock math => new[] { "block:" + math.Content },
            SemanticFencedBlock fence => new[] { "fence:" + fence.SemanticKind + ":" + fence.Content },
            _ => Array.Empty<string>()
        }));

    private static MarkdownSourceSpan? StripOffsets(MarkdownSourceSpan? span) =>
        span.HasValue
            ? new MarkdownSourceSpan(span.Value.StartLine, span.Value.StartColumn ?? 0, span.Value.EndLine, span.Value.EndColumn ?? 0)
            : null;
}
