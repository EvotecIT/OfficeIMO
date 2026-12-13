namespace OfficeIMO.AsciiDoc.Markdown.Tests;

public sealed class AsciiDocEditedContentContractTests {
    [Fact]
    public void ScalarAndInlineEditsAgreeAcrossNativeMarkdownAndWordProjection() {
        const string source = "= Original title\n\nOriginal paragraph\n\n* Original item\n\nNOTE: Original note\n\nOriginal term:: Original definition\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source).Document;
        document.BlocksOfType<AsciiDocHeading>().Single().Title = "Changed title";
        AsciiDocParagraph paragraph = document.BlocksOfType<AsciiDocParagraph>().Single();
        paragraph.Text = "Changed *paragraph*";
        paragraph.Inlines.Items.OfType<AsciiDocTextInline>().Single().Text = "Latest ";
        document.BlocksOfType<AsciiDocListBlock>().Single().Items[0].Text = "Changed item";
        document.BlocksOfType<AsciiDocAdmonitionBlock>().Single().Text = "Changed note";
        AsciiDocDescriptionListItem definition = document.BlocksOfType<AsciiDocDescriptionListBlock>().Single().Items[0];
        definition.Term = "Changed term";
        definition.Description = "Changed definition";

        string native = document.ToAsciiDoc();
        var conversion = document.ToMarkdown(null);
        string markdown = ((conversion.ToMarkdown()));
        foreach (string value in new[] { "Changed title", "Latest", "Changed item", "Changed note", "Changed term", "Changed definition" }) {
            Assert.Contains(value, native, StringComparison.Ordinal);
            Assert.Contains(value, markdown, StringComparison.Ordinal);
        }
        Assert.Equal("Latest *paragraph*", paragraph.Text);
        Assert.DoesNotContain("Original", markdown, StringComparison.Ordinal);
        using var word = conversion.ToWord();
        Assert.Contains("Latest", string.Join(" ", word.Paragraphs.Select(item => item.Text)), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("====")]
    [InlineData("****")]
    [InlineData("--")]
    public void CompoundContainerPreservesAllParagraphsAndLists(string delimiter) {
        string source = delimiter + "\nFirst paragraph.\n\nSecond paragraph.\n\n* List item\n" + delimiter + "\n";
        OfficeIMO.OfficeConversionReport conversionReport2 = null!;
        var result = AsciiDocDocument.Parse(source).Document.ToMarkdown(new() { OnReport = r => conversionReport2 = r });
        var resultReport = (AsciiDocToMarkdownReport)conversionReport2;
        Assert.Equal(2, result.Blocks.OfType<ParagraphBlock>().Count());
        Assert.Single(result.Blocks.OfType<UnorderedListBlock>());
        string markdown = ((result.ToMarkdown()));
        Assert.Contains("First paragraph.", markdown, StringComparison.Ordinal);
        Assert.Contains("Second paragraph.", markdown, StringComparison.Ordinal);
        Assert.Contains("List item", markdown, StringComparison.Ordinal);
        Assert.Equal(AsciiDocMarkdownConversionOutcome.Simplified, Assert.Single(resultReport.NativeDiagnostics).Outcome);
    }

    [Fact]
    public void AttributeAssignmentsCaptureDocumentOrderAndUnsetFinalMetadata() {
        const string source = ":version: one\n:captured: {version}\n:draft:\n\n{version}\n\n:version: two\n:draft!:\n\n{version}\n\n{captured}\n";
        var result = AsciiDocDocument.Parse(source).Document.ToMarkdown(null);
        string[] paragraphs = result.Blocks.OfType<ParagraphBlock>().Select(item => { using var blockDocument = MarkdownDocument.Create(); blockDocument.Add(item); return blockDocument.ToMarkdown(); }).ToArray();
        Assert.Equal(new[] { "one", "two", "one" }, paragraphs.Select(value => value.Trim()));
        Assert.DoesNotContain("draft:", ((result.ToMarkdown())), StringComparison.Ordinal);
    }

    [Fact]
    public void CompoundAttributesAndEditsRemainEffectiveAfterTheContainer() {
        AsciiDocDocument document = AsciiDocDocument.Parse(":value: before\n\n====\n{value}\n\n:value: inside\n\n{value}\n====\n\n{value}\n").Document;
        AsciiDocDelimitedBlock container = document.BlocksOfType<AsciiDocDelimitedBlock>().Single();
        container.Body!.BlocksOfType<AsciiDocParagraph>().Last().Text = "Edited {value}";
        OfficeIMO.OfficeConversionReport conversionReport4 = null!;
        var paragraphs = document.ToMarkdown(new() { OnReport = r => conversionReport4 = r }).Blocks.OfType<ParagraphBlock>()
            .Select(block => { using var blockDocument = MarkdownDocument.Create(); blockDocument.Add(block); return blockDocument.ToMarkdown().Trim(); }).ToArray();
        Assert.Equal(new[] { "before", "Edited inside", "inside" }, paragraphs);
    }

    [Fact]
    public void CompoundFallbackDiagnosticsUseOriginalSourceLines() {
        AsciiDocDocument document = AsciiDocDocument.Parse("= Title\n\n====\ncustom:value[]\n====\n").Document;
        OfficeConversionReport report = null!;
        document.ToMarkdown(new() { OnReport = r => report = r });
        AsciiDocMarkdownConversionDiagnostic inline = Assert.Single(((AsciiDocToMarkdownReport)report).NativeDiagnostics,
            diagnostic => diagnostic.Code == "ADOCMD102");
        Assert.Equal(4, inline.SourceSpan.Start.Line);
    }
}
