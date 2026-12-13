namespace OfficeIMO.AsciiDoc.Markdown.Tests;

public sealed class AsciiDocToMarkdownContractTests {
    [Fact]
    public void RepresentativeDocument_ConvertsThroughTypedMarkdownNodes() {
        const string source =
            "= Guide\n" +
            ":toc: left\n\n" +
            "== Start\n" +
            "Paragraph text\n\n" +
            "* one\n** nested\n\n" +
            "----\ncode();\n----\n" +
            "image::diagram.png[Architecture]\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source).Document;

        OfficeIMO.OfficeConversionReport conversionReport1 = null!;
        var result = document.ToMarkdown(new() { OnReport = r => conversionReport1 = r });
        var resultReport = (AsciiDocToMarkdownReport)conversionReport1;

        Assert.NotNull(result.DocumentHeader);
        Assert.Equal(2, result.Blocks.OfType<HeadingBlock>().Count());
        Assert.Single(result.Blocks.OfType<ParagraphBlock>());
        UnorderedListBlock list = Assert.Single(result.Blocks.OfType<UnorderedListBlock>());
        Assert.Equal(2, list.Items.Count);
        Assert.Equal(1, list.Items[1].Level);
        Assert.Single(result.Blocks.OfType<CodeBlock>());
        Assert.Single(result.Blocks.OfType<ImageBlock>());
        Assert.Empty(resultReport.Diagnostics);
        Assert.Equal(source, document.ToAsciiDoc());
    }

    [Fact]
    public void UnsupportedBlockMacro_IsSourceFallbackWithLocatedDiagnostic() {
        const string source = "diagram::architecture[format=svg]\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source).Document;

        OfficeIMO.OfficeConversionReport conversionReport2 = null!;
        var result = document.ToMarkdown(new() { OnReport = r => conversionReport2 = r });
        var resultReport = (AsciiDocToMarkdownReport)conversionReport2;

        CodeBlock fallback = Assert.Single(result.Blocks.OfType<CodeBlock>());
        Assert.Equal("asciidoc", fallback.Language);
        Assert.Contains("diagram::architecture", fallback.Content);
        AsciiDocMarkdownConversionDiagnostic diagnostic = Assert.Single(resultReport.NativeDiagnostics);
        Assert.Equal(AsciiDocMarkdownConversionOutcome.SourceFallback, diagnostic.Outcome);
        Assert.Equal(0, diagnostic.SourceSpan.Start.Offset);
        Assert.True(resultReport.HasLoss);
    }

    [Fact]
    public void TableSource_ConvertsToTypedMarkdownTable() {
        AsciiDocDocument document = AsciiDocDocument.Parse("|===\n|a |b\n|===\n").Document;

        OfficeIMO.OfficeConversionReport conversionReport3 = null!;
        var result = document.ToMarkdown(new AsciiDocMarkdownExportOptions {
            UnsupportedContent = OfficeIMO.OfficeUnsupportedContentMode.Omit,
            OnReport = r => conversionReport3 = r
        });
        var resultReport = (AsciiDocToMarkdownReport)conversionReport3;

        TableBlock table = Assert.Single(result.Blocks.OfType<TableBlock>());
        Assert.Equal(2, table.RowCells[0].Count);
        Assert.Empty(resultReport.Diagnostics);
    }

    [Fact]
    public void DocumentTitleSectionsAndTableTitle_PreserveHierarchyAndCaptionMetadata() {
        const string source = "= Guide\n\n== Start\n\n.Important values\n|===\n|A |B\n|===\n";

        var result = AsciiDocDocument.Parse(source).Document.ToMarkdown(null);

        Assert.Equal(new[] { 1, 2 }, result.Blocks.OfType<HeadingBlock>().Select(static heading => heading.Level));
        TableBlock table = Assert.Single(result.Blocks.OfType<TableBlock>());
        Assert.Equal("Important values", table.Attributes.GetAttribute("caption"));
        Assert.Contains("caption=\"Important values\"", ((result.ToMarkdown())), StringComparison.Ordinal);
    }

    [Fact]
    public void Comments_AreOmittedByDefaultWithExplicitDiagnostic() {
        AsciiDocDocument document = AsciiDocDocument.Parse("// internal note\nVisible\n").Document;

        OfficeIMO.OfficeConversionReport conversionReport5 = null!;
        var result = document.ToMarkdown(new() { OnReport = r => conversionReport5 = r });
        var resultReport = (AsciiDocToMarkdownReport)conversionReport5;

        Assert.Single(result.Blocks.OfType<ParagraphBlock>());
        Assert.Equal("ADOCMD031", Assert.Single(resultReport.Diagnostics).Code);
    }

    [Fact]
    public void TypedMarkdownProjection_UsesExistingWordBridge() {
        const string source = "= Guide\n\n== Start\nParagraph text\n\n* one\n* two\n";
        var conversion = AsciiDocDocument.Parse(source).Document.ToMarkdown(null);

        using var word = conversion.ToWord();
        string visibleText = string.Join(" ", word.Paragraphs.Select(paragraph => paragraph.Text));

        Assert.Contains("Guide", visibleText, StringComparison.Ordinal);
        Assert.Contains("Start", visibleText, StringComparison.Ordinal);
        Assert.Contains("Paragraph text", visibleText, StringComparison.Ordinal);
        Assert.Contains("one", visibleText, StringComparison.Ordinal);
    }

    [Fact]
    public void DirectPdfAdapter_PreservesProjectionDiagnosticsAndProducesPdf() {
        const string source = "= Guide\n:stem: asciimath\n\n== Start\nParagraph with stem:[x^2].\n\n|===\n|Name |Value\n|===\n";
        var result = AsciiDocDocument.Parse(source).Document.ConvertToPdfWithEvidence(null, default);
        byte[] bytes = result.ToBytes();
        AsciiDocToMarkdownReport projection = Assert.IsType<AsciiDocToMarkdownReport>(
            Assert.Single(result.SourceConversionReports));

        Assert.True(bytes.Length > 100);
        Assert.Equal("%PDF-", Encoding.ASCII.GetString(bytes, 0, 5));
        Assert.Contains(projection.Diagnostics, diagnostic => diagnostic.Code == "ADOCMD103");
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "ADOCMD103");
        Assert.True(result.HasLoss);
    }

    [Fact]
    public void InlineSemantics_AttributesLinksImagesAndFormattingUseTypedMarkdownNodes() {
        const string source =
            ":product: OfficeIMO\n" +
            "Use *{product}* with _care_, `code`, <<intro,Introduction>>, image:icon.svg[Icon], and stem:[x^2].\n";

        OfficeIMO.OfficeConversionReport conversionReport7 = null!;
        var result = AsciiDocDocument.Parse(source).Document.ToMarkdown(new() { OnReport = r => conversionReport7 = r });
        var resultReport = (AsciiDocToMarkdownReport)conversionReport7;
        ParagraphBlock paragraph = Assert.Single(result.Blocks.OfType<ParagraphBlock>());

        Assert.Contains(paragraph.Inlines.Nodes, node => node is BoldSequenceInline);
        Assert.Contains(paragraph.Inlines.Nodes, node => node is ItalicSequenceInline);
        Assert.Single(paragraph.Inlines.Nodes.OfType<CodeSpanInline>());
        Assert.Equal("x^2", Assert.Single(paragraph.Inlines.Nodes.OfType<MathInline>()).Source);
        Assert.Contains(paragraph.Inlines.Nodes, node => node is LinkInline);
        Assert.Contains(paragraph.Inlines.Nodes, node => node is ImageInline);
        Assert.Contains("OfficeIMO", paragraph.Inlines.Nodes.OfType<BoldSequenceInline>().Single().Inlines.Nodes.OfType<MarkdownTextRun>().Single().Text);
        Assert.DoesNotContain(resultReport.Diagnostics, diagnostic => diagnostic.Code == "ADOCMD103");
    }

    [Fact]
    public void Phase1Blocks_ConvertToDefinitionsCalloutsCompoundListsAndStructuredTables() {
        const string source =
            "Term:: Definition\n\n" +
            "WARNING: Be careful\n\n" +
            "* item\n+\ncontinued\n\n" +
            "[cols=2*,%header]\n" +
            "|===\n|Name |Value\n2+|spanning\n|===\n";

        OfficeIMO.OfficeConversionReport conversionReport8 = null!;
        var result = AsciiDocDocument.Parse(source).Document.ToMarkdown(new() { OnReport = r => conversionReport8 = r });
        var resultReport = (AsciiDocToMarkdownReport)conversionReport8;

        Assert.Single(result.Blocks.OfType<DefinitionListBlock>());
        Assert.Single(result.Blocks.OfType<CalloutBlock>());
        UnorderedListBlock list = Assert.Single(result.Blocks.OfType<UnorderedListBlock>());
        Assert.Single(list.Items[0].NestedBlocks.OfType<ParagraphBlock>());
        Assert.DoesNotContain(result.Blocks.OfType<ParagraphBlock>(), paragraph =>
            paragraph.Inlines.Nodes.OfType<MarkdownTextRun>().Any(text => text.Text == "continued"));
        TableBlock table = Assert.Single(result.Blocks.OfType<TableBlock>());
        Assert.Equal(2, table.HeaderCells.Count);
        Assert.Equal(2, table.GetCell(0, 0)!.ColumnSpan);
        Assert.Contains(resultReport.Diagnostics, diagnostic => diagnostic.Code == "ADOCMD041");
    }

    [Fact]
    public void BlockMetadata_MapsToMarkdownAttributesCaptionAndCodeLanguage() {
        const string source = ".Example\n[[sample]]\n[source,csharp,.wide]\n----\ncode\n----\n";

        OfficeIMO.OfficeConversionReport conversionReport9 = null!;
        CodeBlock code = Assert.Single(AsciiDocDocument.Parse(source).Document.ToMarkdown(new() { OnReport = r => conversionReport9 = r }).Blocks.OfType<CodeBlock>());

        Assert.Equal("csharp", code.Language);
        Assert.Equal("Example", code.Caption);
        Assert.Equal("sample", code.Attributes.ElementId);
        Assert.Contains("wide", code.Attributes.Classes);
    }
}
