namespace OfficeIMO.AsciiDoc.Markdown.Tests;

public sealed class MarkdownAsciiDocEscapingContractTests {
    [Theory]
    [InlineData("= Literal text")]
    [InlineData(".Title")]
    [InlineData("----")]
    [InlineData("include::secret[]")]
    [InlineData("NOTE: literal paragraph")]
    [InlineData(":attribute: value")]
    [InlineData("Term:: literal definition")]
    [InlineData("// literal comment")]
    [InlineData("[literal-role]")]
    [InlineData("[[literal-anchor]]")]
    public void TypedPlainParagraphsRemainLiteral(string literal) {
        MarkdownDocument source = MarkdownDocument.Create();
        source.Add(new ParagraphBlock(new InlineSequence().Text(literal)));
        OfficeIMO.OfficeConversionReport conversionReport1 = null!;
        var result = source.ToAsciiDoc(new() { OnReport = r => conversionReport1 = r });
        var resultReport = (MarkdownToAsciiDocReport)conversionReport1;
        Assert.Single(result.Blocks.OfType<AsciiDocParagraph>());
        OfficeIMO.OfficeConversionReport conversionReport2 = null!;
        var reopened = result.ToMarkdown(new() { OnReport = r => conversionReport2 = r });
        var reopenedReport = (AsciiDocToMarkdownReport)conversionReport2;
        ParagraphBlock paragraph = Assert.Single(reopened.Blocks.OfType<ParagraphBlock>());
        Assert.Equal(literal, string.Concat(paragraph.Inlines.Nodes.OfType<MarkdownTextRun>().Select(text => text.Text)));
        Assert.False(resultReport.HasLoss);
        Assert.False(reopenedReport.HasLoss);
    }

    [Theory]
    [InlineData("a**b**c")]
    [InlineData("a*b*c")]
    [InlineData("a`b`c")]
    public void IntrawordFormattingSurvivesNativeProjection(string markdown) {
        MarkdownDocument source = MarkdownDocument.Parse(markdown);
        OfficeIMO.OfficeConversionReport conversionReport3 = null!;
        var result = source.ToAsciiDoc(new() { OnReport = r => conversionReport3 = r });
        var resultReport = (MarkdownToAsciiDocReport)conversionReport3;
        OfficeIMO.OfficeConversionReport conversionReport4 = null!;
        Assert.Equal(source.ToMarkdown(), result.ToMarkdown(new() { OnReport = r => conversionReport4 = r }).ToMarkdown());
        Assert.False(resultReport.HasLoss);
    }

    [Fact]
    public void CodeSpanPreservesLiteralFormattingCharacters() {
        var content = new InlineSequence().Code("*literal* {attribute} \\ `code`");
        MarkdownDocument source = MarkdownDocument.Create();
        source.Add(new ParagraphBlock(content));
        MarkdownDocument reopened = source.ToAsciiDoc().ToMarkdown();
        CodeSpanInline code = Assert.Single(Assert.Single(reopened.Blocks.OfType<ParagraphBlock>()).Inlines.Nodes.OfType<CodeSpanInline>());
        Assert.Equal("*literal* {attribute} \\ `code`", code.Text);
    }
}
