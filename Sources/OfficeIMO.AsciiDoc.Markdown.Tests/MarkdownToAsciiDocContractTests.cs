namespace OfficeIMO.AsciiDoc.Markdown.Tests;

public sealed class MarkdownToAsciiDocContractTests {
    [Fact]
    public void RepresentativeMarkdown_ConvertsToCanonicalLosslessAsciiDoc() {
        const string markdown =
            "---\nproduct: OfficeIMO\n---\n\n" +
            "# Guide\n\n" +
            "## Start\n\n" +
            "Use **bold**, *italic*, `code`, [intro](#intro), and ![Icon](icon.svg).\n\n" +
            "- one\n- two\n\n" +
            "```csharp\nConsole.WriteLine();\n```\n\n" +
            "| Name | Value |\n| --- | --- |\n| A | B |\n";
        MarkdownDocument document = MarkdownDocument.Parse(markdown);

        OfficeIMO.OfficeConversionReport conversionReport1 = null!;
        var result = document.ToAsciiDoc(new() { OnReport = r => conversionReport1 = r });
        var resultReport = (MarkdownToAsciiDocReport)conversionReport1;

        Assert.StartsWith(":product: OfficeIMO\n\n= Guide\n\n== Start\n", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("*bold*", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("_italic_", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("<<intro,intro>>", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("image:icon.svg[Icon]", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("[source,csharp]\n----", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("[cols=2*,%header]\n|===", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Equal(resultReport.GeneratedSource, result.ToAsciiDoc());
        Assert.True(result.SyntaxTree.IsLossless);
        Assert.False(resultReport.HasLoss);
    }

    [Fact]
    public void NestedFrontMatter_BecomesOneAttributePerScalar() {
        MarkdownDocument document = MarkdownDocument.Parse("---\ntitle: Guide\nauthor:\n  name: Ada\n  email: ada@example.com\ntags: [docs, yaml]\n---\n\nBody\n");

        OfficeIMO.OfficeConversionReport conversionReport = null!;
        document.ToAsciiDoc(new() { OnReport = r => conversionReport = r });
        string source = ((MarkdownToAsciiDocReport)conversionReport).GeneratedSource;

        Assert.StartsWith(":title: Guide\n:author-name: Ada\n:author-email: ada@example.com\n:tags: docs, yaml\n\n", source, StringComparison.Ordinal);
    }

    [Fact]
    public void StructuredTableSpans_SurviveAsciiDocMarkdownAsciiDocRoundTrip() {
        const string source = "[cols=2*,%header]\n|===\n|A |B\n2+|wide\n|===\n";
        var markdown = AsciiDocDocument.Parse(source).ToMarkdown(null);

        var roundTrip = markdown.ToAsciiDoc(null);
        AsciiDocTableBlock table = Assert.Single(roundTrip.BlocksOfType<AsciiDocTableBlock>());

        Assert.Equal(2, table.Table.Cells[2].ColumnSpan);
        Assert.True(table.Table.Rows[0].IsHeader);
    }

    [Fact]
    public void MergedCells_KeepEveryCellInItsColumn() {
        // The last row starts below a merged cell and has nothing in its last column.
        const string source = "[cols=3*,%header]\n|===\n|A |B |C\n.2+|North |1 |2\n|3 |4\n2+|Total\n|===\n";
        MarkdownDocument markdown = AsciiDocDocument.Parse(source).ToMarkdown(null);

        AsciiDocTableBlock table = Assert.Single(markdown.ToAsciiDoc(null).BlocksOfType<AsciiDocTableBlock>());

        Assert.Equal(new[] { "A 1x1", "B 1x1", "C 1x1", "North 1x2", "1 1x1", "2 1x1", "3 1x1", "4 1x1", "Total 2x1", " 1x1" }, table.Table.Cells
            .Select(static cell => cell.Content.Trim() + " " + cell.ColumnSpan + "x" + cell.RowSpan));
        Assert.Equal(new[] { 0, 1, 2, 0, 1, 2, 1, 2, 0, 2 }, table.Table.Cells.Select(static cell => cell.ColumnIndex));
    }

    [Fact]
    public void MergedCells_KeepACoveredLastRow() {
        MarkdownDocument markdown = AsciiDocDocument.Parse("[cols=1*,%header]\n|===\n|H\n.2+|x\n|===\n").ToMarkdown(null);

        MarkdownDocument again = markdown.ToAsciiDoc(null).ToMarkdown(null);

        foreach (MarkdownDocument document in new[] { markdown, again }) {
            TableBlock table = Assert.Single(document.Blocks.OfType<TableBlock>());
            Assert.Equal(2, table.Rows.Count);
            Assert.Equal(2, table.RowCells[0][0].RowSpan);
        }
    }

    [Fact]
    public void DefinitionsCalloutsAndCompoundListChildren_MapBackToNativeBlocks() {
        var document = MarkdownDocument.Create();
        var definitions = new DefinitionListBlock();
        definitions.AddEntry(new DefinitionListEntry(
            new InlineSequence().Text("Term"),
            new IMarkdownBlock[] { new ParagraphBlock(new InlineSequence().Text("Definition")) }));
        document.Add(definitions);
        document.Add(new CalloutBlock("warning", string.Empty, new IMarkdownBlock[] {
            new ParagraphBlock(new InlineSequence().Text("Be careful"))
        }));
        var list = new UnorderedListBlock();
        var item = ListItem.Text("item");
        item.AddNestedBlock(new CodeBlock("text", "attached"));
        list.AddItem(item);
        document.Add(list);

        OfficeIMO.OfficeConversionReport conversionReport4 = null!;
        var result = document.ToAsciiDoc(new() { OnReport = r => conversionReport4 = r });
        var resultReport = (MarkdownToAsciiDocReport)conversionReport4;

        Assert.Contains("Term:: Definition", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("WARNING: Be careful", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("* item\n+\n[source,text]", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Single(result.BlocksOfType<AsciiDocDescriptionListBlock>());
        Assert.Single(result.BlocksOfType<AsciiDocAdmonitionBlock>());
        Assert.Single(result.BlocksOfType<AsciiDocListContinuation>());
    }

    [Fact]
    public void UnsupportedMarkdownBlock_IsVisibleAndDiagnosed() {
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddHorizontalRule();

        OfficeIMO.OfficeConversionReport conversionReport5 = null!;
        var result = document.ToAsciiDoc(new() { OnReport = r => conversionReport5 = r });
        var resultReport = (MarkdownToAsciiDocReport)conversionReport5;

        Assert.Contains("[source,markdown]", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("---", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Equal(AsciiDocMarkdownConversionOutcome.SourceFallback, Assert.Single(resultReport.NativeDiagnostics).Outcome);
        Assert.True(resultReport.HasLoss);
    }

    [Fact]
    public void RequestedLineEnding_IsUsedThroughoutGeneratedSource() {
        MarkdownDocument document = MarkdownDocument.Parse("# Title\n\nParagraph\n");

        OfficeIMO.OfficeConversionReport conversionReport6 = null!;
        var result = document.ToAsciiDoc(new MarkdownAsciiDocExportOptions { Output = { NewLine = "\r\n" }, OnReport = r => conversionReport6 = r });
        var resultReport = (MarkdownToAsciiDocReport)conversionReport6;

        Assert.DoesNotContain("\n", resultReport.GeneratedSource.Replace("\r\n", string.Empty), StringComparison.Ordinal);
        Assert.Equal(resultReport.GeneratedSource, result.ToAsciiDoc());
    }

    [Fact]
    public void CodeContainingListingFence_UsesALongerDelimiterWithoutChangingContent() {
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddCode("text", "before\n----\nafter");

        OfficeIMO.OfficeConversionReport conversionReport7 = null!;
        var result = document.ToAsciiDoc(new() { OnReport = r => conversionReport7 = r });
        var resultReport = (MarkdownToAsciiDocReport)conversionReport7;

        Assert.Contains("-----\nbefore\n----\nafter\n-----", resultReport.GeneratedSource, StringComparison.Ordinal);
        AsciiDocDelimitedBlock block = Assert.Single(result.BlocksOfType<AsciiDocDelimitedBlock>());
        Assert.Equal("before\n----\nafter\n", block.Content);
        Assert.DoesNotContain(resultReport.NativeDiagnostics, static diagnostic => diagnostic.Feature == "code-delimiter");
    }

    [Fact]
    public void TableColumnCount_IncludesLogicalColumnSpans() {
        TableBlock table = Assert.Single(MarkdownDocument.Parse("| H |\n| --- |\n| wide |\n").Blocks.OfType<TableBlock>());
        table.GetCell(0, 0)!.ColumnSpan = 2;

        using var addedDocument = MarkdownDocument.Create();
        addedDocument.Add(table);
        OfficeIMO.OfficeConversionReport conversionReport8 = null!;
        var result = addedDocument.ToAsciiDoc(new() { OnReport = r => conversionReport8 = r });
        var resultReport = (MarkdownToAsciiDocReport)conversionReport8;

        Assert.Contains("[cols=2*", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Equal(2, Assert.Single(result.BlocksOfType<AsciiDocTableBlock>()).Table.ColumnCount);
    }
}
