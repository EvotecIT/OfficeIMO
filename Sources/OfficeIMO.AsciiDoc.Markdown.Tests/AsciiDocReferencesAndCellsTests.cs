namespace OfficeIMO.AsciiDoc.Markdown.Tests;

public sealed class AsciiDocReferencesAndCellsTests {
    [Fact]
    public void AdjacentFootnotesAndQuotedProseReachMarkdownWithoutLoss() {
        const string source = "doublefootnote:[Don't forget *this*.] and link:guide.pdf[Don't miss it].";
        OfficeIMO.OfficeConversionReport conversionReport1 = null!;
        var conversion = AsciiDocDocument.Parse(source).Document.ToMarkdown(new() { OnReport = r => conversionReport1 = r });
        var conversionReport = (AsciiDocToMarkdownReport)conversionReport1;

        Assert.Single(conversion.Blocks.OfType<FootnoteDefinitionBlock>());
        string markdown = conversion.ToMarkdown();
        Assert.Contains("double[^", markdown);
        Assert.Contains("Don't forget **this**.", markdown);
        Assert.Contains("[Don't miss it](guide.pdf)", markdown);
        Assert.False(conversionReport.HasLoss);
    }

    [Fact]
    public void ReplacingTableContentRefreshesTheTypedModelAndConversion() {
        var document = AsciiDocDocument.Parse("[cols=\"2\"]\n|===\n|Old |Value\n|===\n").Document;
        var block = document.BlocksOfType<AsciiDocTableBlock>().Single();
        block.Content = "|New |Cells\n";
        Assert.Equal(new[] { "New", "Cells" }, block.Table.Cells.Select(cell => cell.Value));
        block.Table.Cells[0].Value = "Edited";
        Assert.Contains("Edited", block.Content);
        Assert.Contains("Edited", document.ToAsciiDoc());
        OfficeIMO.OfficeConversionReport conversionReport2 = null!;
        string markdown = document.ToMarkdown(new() { OnReport = r => conversionReport2 = r }).ToMarkdown();
        Assert.Contains("Edited", markdown);
        Assert.DoesNotContain("Old", markdown);
    }

    [Fact]
    public void InlineCellFootnotesReferencesAndEditsShareTheNativeModel() {
        var document = AsciiDocDocument.Parse("[[section]]\n== A section\n\n[cols=\"1\"]\n|===\n|See xref:section[] footnote:note[*Cell note*].\n|===\n").Document;
        var cell = document.BlocksOfType<AsciiDocTableBlock>().Single().Table.Cells.Single();
        var note = cell.Inlines!.Items.OfType<AsciiDocFootnoteInline>().Single();
        note.AttributeList = "*Edited note*";
        Assert.Contains("Edited note", document.ToAsciiDoc());
        OfficeIMO.OfficeConversionReport conversionReport3 = null!;
        var converted = document.ToMarkdown(new() { OnReport = r => conversionReport3 = r });
        var convertedReport = (AsciiDocToMarkdownReport)conversionReport3;
        Assert.Single(converted.Blocks.OfType<FootnoteDefinitionBlock>());
        Assert.Contains("**Edited note**", converted.ToMarkdown());
        Assert.Contains("[A section](#section)", converted.ToMarkdown());
        Assert.DoesNotContain(convertedReport.Diagnostics, issue => issue.Code == "ADOCREF003" || issue.Code == "ADOCMD104");
    }

    [Fact]
    public void ConvertingOneBlockUsesInheritedAttributesAndOnlyItsReferencedDefinitions() {
        var document = AsciiDocDocument.Parse(":value: inherited\n\nFirst footnote:first[{value}].\n\nSecond footnote:second[Elsewhere].\n").Document;
        var paragraph = document.BlocksOfType<AsciiDocParagraph>().First();
        var attributes = document.GetBlockContexts().First(context => context.Block == paragraph).Attributes;
        MarkdownDocument converted = paragraph.ToMarkdown(attributes);
        Assert.Contains("inherited", converted.ToMarkdown());
        converted = paragraph.ToMarkdown(attributes, new AsciiDocMarkdownExportOptions { References = AsciiDocReferenceCatalog.Create(document) });
        Assert.Single(converted.Blocks.OfType<FootnoteDefinitionBlock>());
        Assert.DoesNotContain("Elsewhere", converted.ToMarkdown());
    }

    [Theory]
    [InlineData("<4> Four\n<5> Five\n", "4. Four", "5. Five")]
    [InlineData("<4> Four\n<8> Eight\n", "(4) Four", "(8) Eight")]
    public void CalloutExplanationsKeepTheirNumbers(string source, string first, string second) {
        OfficeIMO.OfficeConversionReport conversionReport6 = null!;
        var converted = AsciiDocDocument.Parse(source).Document.ToMarkdown(new() { OnReport = r => conversionReport6 = r });
        var convertedReport = (AsciiDocToMarkdownReport)conversionReport6;
        string markdown = converted.ToMarkdown();
        Assert.Contains(first, markdown);
        Assert.Contains(second, markdown);
        Assert.Contains(convertedReport.Diagnostics, issue => issue.Code == "ADOCMD052");
    }
    [Fact]
    public void ColumnStylesAndRepetitionDriveRichCellBodies() {
        AsciiDocDocument document = AsciiDocDocument.Parse("[cols=\"2*a,1\"]\n|===\n|First\n\n* Item\n\n|Second\n\nParagraph\n\n|Plain\n|===\n").Document;
        AsciiDocTable table = document.BlocksOfType<AsciiDocTableBlock>().Single().Table;
        Assert.Equal(3, table.ColumnCount);
        Assert.Equal(new[] { 'a', 'a', 'd' }, table.Cells.Select(cell => cell.Style));
        Assert.Single(table.Cells[0].Body!.BlocksOfType<AsciiDocListBlock>());
        Assert.Equal(2, table.Cells[1].Body!.BlocksOfType<AsciiDocParagraph>().Count());
        Assert.Null(table.Cells[2].Body);
        OfficeIMO.OfficeConversionReport conversionReport7 = null!;
        Assert.Contains(document.ToMarkdown(new() { OnReport = r => conversionReport7 = r }).Blocks.OfType<TableBlock>().Single().ChildBlocks, block => block is UnorderedListBlock);
    }

    [Fact]
    public void LabeledUrlsPreserveRichLabelsAndSourceOrderedAttributes() {
        const string source = ":host: example.org\n\nhttps://{host}/guide[*Read* the guide]\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source).Document;
        Assert.Equal(source, document.ToAsciiDoc());
        OfficeIMO.OfficeConversionReport conversionReport8 = null!;
        var conversion = document.ToMarkdown(new() { OnReport = r => conversionReport8 = r });
        var conversionReport = (AsciiDocToMarkdownReport)conversionReport8;
        Assert.Contains("[**Read** the guide](https://example.org/guide)", conversion.ToMarkdown());
        Assert.DoesNotContain(conversionReport.Diagnostics, diagnostic => diagnostic.Code == "ADOCMD102");
    }

    [Fact]
    public void AnonymousAndRepeatedNamedFootnotesKeepEditsAndDefinitionAttributeState() {
        const string source = ":version: one\n\nText footnote:shared[Version {version} with *emphasis*.] and footnote:[Anonymous.].\n\n:version: two\n\nAgain footnote:shared[].\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source).Document;
        var note = document.BlocksOfType<AsciiDocParagraph>().First().Inlines.Items.OfType<AsciiDocFootnoteInline>().First();
        note.AttributeList = "Version {version} with *new emphasis*.";
        Assert.Contains("with *new emphasis*", document.ToAsciiDoc());
        OfficeIMO.OfficeConversionReport conversionReport9 = null!;
        var conversion = document.ToMarkdown(new() { OnReport = r => conversionReport9 = r });
        var conversionReport = (AsciiDocToMarkdownReport)conversionReport9;
        Assert.Equal(2, conversion.Blocks.OfType<FootnoteDefinitionBlock>().Count());
        string markdown = conversion.ToMarkdown();
        Assert.Contains("Version one with **new emphasis**.", markdown);
        Assert.Contains("Anonymous.", markdown);
        Assert.DoesNotContain("Version two", markdown);
        Assert.DoesNotContain(conversionReport.NativeDiagnostics, diagnostic => diagnostic.Feature == "footnote");
    }

    [Fact]
    public void ReferenceCatalogBindsBibliographyLabelsAndReportsDuplicateOrDanglingTargets() {
        const string source = "See <<ref>> and <<missing>>.\n\n* [[[ref,12]]] First reference.\n* [[[ref,13]]] Duplicate.\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source).Document;
        var catalog = AsciiDocReferenceCatalog.Create(document);
        Assert.True(catalog.Targets["ref"].IsBibliography);
        Assert.Equal("12", catalog.Targets["ref"].Label);
        Assert.Contains(catalog.Diagnostics, diagnostic => diagnostic.Code == "ADOCREF001");
        Assert.Contains(catalog.Diagnostics, diagnostic => diagnostic.Code == "ADOCREF003");
        OfficeIMO.OfficeConversionReport conversionReport10 = null!;
        MarkdownDocument converted = document.ToMarkdown(new() { OnReport = r => conversionReport10 = r });
        string markdown = converted.ToMarkdown();
        Assert.Contains("(#ref)", markdown);
        Assert.Contains(converted.Blocks.OfType<ParagraphBlock>().First().Inlines.Nodes.OfType<LinkInline>(), link => link.Text == "[12]");
        Assert.Equal(source, document.ToAsciiDoc());
    }

    [Fact]
    public void AsciiDocTableCellsKeepMultipleBlocksAndTypedEdits() {
        const string source = "[cols=\"1,1\"]\n|===\na|First paragraph.\n\nSecond paragraph.\n\n* First item\n* Second item\n\n|Other cell\n|===\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source).Document;
        AsciiDocTableCell cell = document.BlocksOfType<AsciiDocTableBlock>().Single().Table.Cells.First();
        Assert.Equal(2, cell.Body!.BlocksOfType<AsciiDocParagraph>().Count());
        cell.Body.BlocksOfType<AsciiDocParagraph>().Last().Text = "Changed paragraph.";
        Assert.Contains("Changed paragraph.", document.ToAsciiDoc());
        OfficeIMO.OfficeConversionReport conversionReport11 = null!;
        TableBlock table = document.ToMarkdown(new() { OnReport = r => conversionReport11 = r }).Blocks.OfType<TableBlock>().Single();
        Assert.Contains(table.ChildBlocks, block => block is UnorderedListBlock);
        Assert.Contains(table.ChildBlocks.OfType<ParagraphBlock>(), paragraph => ((IMarkdownBlock)paragraph).RenderMarkdown().Contains("Changed paragraph."));
        Assert.Contains("First item", ((IMarkdownBlock)table).RenderMarkdown());
    }
}
