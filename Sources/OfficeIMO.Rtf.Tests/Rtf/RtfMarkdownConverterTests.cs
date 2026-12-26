using OfficeIMO.Drawing;
using OfficeIMO.Markdown;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Markdown;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfMarkdownConverterTests {
    [Fact]
    public void AReportKeepsTakingFindingsAfterTheWriterAddedItsOwn() {
        using RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi caf\u233?}");
        using var stream = new MemoryStream();
        var report = Assert.IsType<RtfConversionReport>(document.SaveAsMarkdown(stream, new RtfMarkdownExportOptions { Output = { Encoding = System.Text.Encoding.ASCII } }));
        Assert.Contains(report.Diagnostics, finding => finding.Location == "Encoding");

        report.Add(OfficeDiagnosticSeverity.Warning, "LATER", "Found later.", RtfConversionAction.Omitted);

        Assert.Contains(report.Diagnostics, finding => finding.Code == "LATER");
        Assert.Contains(report.Diagnostics, finding => finding.Location == "Encoding");
    }

    [Fact]
    public async Task BidirectionalBridgeExposesBytesStreamsAndRealIoAsyncSaves() {
        RtfDocument rtf = RtfDocument.Create();
        rtf.AddParagraph("RTF to Markdown");

        Assert.Equal("RTF to Markdown", Encoding.UTF8.GetString(System.Text.Encoding.UTF8.GetBytes(rtf.ToMarkdown().ToMarkdown())).Trim());
        using MemoryStream markdownStream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(rtf.ToMarkdown().ToMarkdown()));
        Assert.Equal(0, markdownStream.Position);
        using var savedMarkdown = new MemoryStream();
        await rtf.SaveAsMarkdownAsync(savedMarkdown);
        Assert.Contains("RTF to Markdown", Encoding.UTF8.GetString(savedMarkdown.ToArray()), StringComparison.Ordinal);

        MarkdownDocument markdown = MarkdownDocument.Create();
        markdown.AddParagraph("Markdown to RTF");
        byte[] rtfBytes = markdown.ToRtf().ToBytes();
        Assert.StartsWith("{\\rtf", Encoding.UTF8.GetString(rtfBytes), StringComparison.Ordinal);
        using var savedRtf = new MemoryStream();
        await markdown.SaveAsRtfAsync(savedRtf);
        Assert.Equal(rtfBytes, savedRtf.ToArray());

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            markdown.SaveAsRtfAsync(new MemoryStream(), cancellationToken: cancellation.Token));
    }

    [Fact]
    public void RtfDocumentToMarkdownPreservesCoreInlineBlocksListsAndTables() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("Hello ");
        paragraph.AddText("bold").Bold();
        paragraph.AddText(" and ");
        paragraph.AddText("italic").Italic();
        paragraph.AddText(" with ");
        paragraph.AddText("strike").Strikethrough();
        paragraph.AddText(" plus ");
        paragraph.AddText("link").Hyperlink(new Uri("https://evotec.xyz"));

        document.AddParagraph("One").List(kind: RtfListKind.Bullet);
        document.AddParagraph("Two").List(kind: RtfListKind.Bullet);

        RtfTable table = document.AddTable(2, 2);
        table.Rows[0].Cells[0].AddParagraph("Name");
        table.Rows[0].Cells[1].AddParagraph("Value");
        table.Rows[1].Cells[0].AddParagraph("Alpha");
        table.Rows[1].Cells[1].AddParagraph("Beta");

        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.Contains("**bold**", markdown);
        Assert.Contains("*italic*", markdown);
        Assert.Contains("~~strike~~", markdown);
        Assert.Contains("[link](https://evotec.xyz/)", markdown);
        Assert.Contains("- One", markdown);
        Assert.Contains("| Name | Value |", markdown);
        Assert.Contains("| Alpha | Beta |", markdown);
    }

    [Fact]
    public void MarkdownToRtfDocumentPreservesHeadingsInlinesListsAndTables() {
        string markdown = """
            # Title

            Hello **bold** and _italic_ with [link](https://evotec.xyz).

            - One
            - Two

            | Name | Value |
            | --- | --- |
            | Alpha | Beta |
            """;

        RtfDocument document = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Equal("Title", document.Paragraphs[0].ToPlainText());
        Assert.Equal(0, document.Paragraphs[0].OutlineLevel);
        Assert.Contains(document.Paragraphs[1].Runs, run => run.Text == "bold" && run.Bold);
        Assert.Contains(document.Paragraphs[1].Runs, run => run.Text == "italic" && run.Italic);
        Assert.Contains(document.Paragraphs[1].Runs, run => run.Text == "link" && run.Hyperlink != null);
        Assert.Contains(document.Paragraphs, paragraph => paragraph.ListKind == RtfListKind.Bullet && paragraph.ToPlainText() == "One");
        Assert.Contains(document.Blocks, block => block is RtfTable);
    }

    [Fact]
    public void MarkdownRtfMarkdownRoundTripKeepsReadableSemanticMarkdown() {
        string markdown = """
            ## Overview

            This is **important** and includes `code`.
            """;

        RtfDocument document = MarkdownDocument.Parse(markdown).ToRtf();
        string roundTripMarkdown = document.ToMarkdown().ToMarkdown();

        Assert.Contains("## Overview", roundTripMarkdown);
        Assert.Contains("**important**", roundTripMarkdown);
        Assert.Contains("code", roundTripMarkdown);
    }

    [Fact]
    public void MarkdownImagesEmitDiagnosticWhenBinaryPayloadIsNotProvided() {
        var options = new MarkdownRtfExportOptions();

        RtfConversionResult<RtfDocument> result = MarkdownDocument.Parse("![Logo](logo.png)").ConvertToRtfWithEvidence(options);
        RtfDocument document = result.Value;

        Assert.Contains(document.Paragraphs, paragraph => paragraph.ToPlainText().IndexOf("[Image: Logo]", StringComparison.Ordinal) >= 0);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "MDRTF003");
    }

    [Fact]
    public void RtfDocumentToMarkdownEscapesLiteralHtmlAndMarkdownText() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("<u>literal</u>");
        RtfTable table = document.AddTable(2, 1);
        table.Rows[0].RepeatHeader = true;
        table.Rows[0].Cells[0].AddParagraph("Header");
        table.Rows[1].Cells[0].AddParagraph("**not bold**");

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Contains("&lt;u&gt;literal&lt;/u&gt;", markdown, StringComparison.Ordinal);
        Assert.Contains(@"\*\*not bold\*\*", markdown, StringComparison.Ordinal);
        Assert.Contains(roundTrip.Paragraphs, paragraph => paragraph.ToPlainText() == "<u>literal</u>" && paragraph.Runs.All(run => run.UnderlineStyle == OfficeTextDecorationStyle.None));
        RtfTable roundTripTable = Assert.IsType<RtfTable>(roundTrip.Blocks.OfType<RtfTable>().Single());
        Assert.Equal("**not bold**", roundTripTable.Rows[1].Cells[0].Paragraphs[0].ToPlainText());
        Assert.DoesNotContain(roundTripTable.Rows[1].Cells[0].Paragraphs[0].Runs, run => run.Bold);
    }

    [Fact]
    public void RtfDocumentToMarkdownPreservesCombinedFormattingAndLinks() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("link").Bold().Hyperlink(new Uri("https://evotec.xyz"));
        paragraph.AddText(" ");
        paragraph.AddText("underlined").Bold().UnderlineStyle(OfficeTextDecorationStyle.Single);

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Contains("[**link**](https://evotec.xyz/)", markdown, StringComparison.Ordinal);
        Assert.Contains("**<u>underlined</u>**", markdown, StringComparison.Ordinal);
        Assert.Contains(roundTrip.Paragraphs[0].Runs, run => run.Text == "link" && run.Bold && run.Hyperlink != null);
        Assert.Contains(roundTrip.Paragraphs[0].Runs, run => run.Text == "underlined" && run.Bold && run.UnderlineStyle != OfficeTextDecorationStyle.None);
    }

    [Fact]
    public void RtfDocumentToMarkdownPreservesUnderlineWithVerticalPosition() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph().AddText("raised").UnderlineStyle(OfficeTextDecorationStyle.Single).VerticalPosition = RtfVerticalPosition.Superscript;

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Contains("<u><sup>raised</sup></u>", markdown, StringComparison.Ordinal);
        Assert.Contains(roundTrip.Paragraphs[0].Runs, run =>
            run.Text == "raised" &&
            run.UnderlineStyle != OfficeTextDecorationStyle.None &&
            run.VerticalPosition == RtfVerticalPosition.Superscript);
    }

    [Fact]
    public void MarkdownToRtfDocumentPreservesHtmlInlineFormattingTags() {
        RtfDocument document = MarkdownDocument.Parse("<u>under</u> <sup>up</sup> <sub>down</sub>").ToRtf();

        RtfParagraph paragraph = Assert.Single(document.Paragraphs);
        Assert.Contains(paragraph.Runs, run => run.Text == "under" && run.UnderlineStyle != OfficeTextDecorationStyle.None);
        Assert.Contains(paragraph.Runs, run => run.Text == "up" && run.VerticalPosition == RtfVerticalPosition.Superscript);
        Assert.Contains(paragraph.Runs, run => run.Text == "down" && run.VerticalPosition == RtfVerticalPosition.Subscript);
    }

    [Fact]
    public void MarkdownToRtfDocumentRejectsUnsupportedHtmlNestedInSupportedWrapper() {
        var options = new MarkdownRtfExportOptions();

        RtfConversionResult<RtfDocument> result = MarkdownDocument.Parse("<u><span>x</span></u>").ConvertToRtfWithEvidence(options);
        RtfDocument document = result.Value;

        Assert.Empty(document.Paragraphs);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "MDRTF004");
    }

    [Fact]
    public void MarkdownToRtfDocumentPreservesDecodedEntityTextInsideHtmlWrappers() {
        RtfDocument document = MarkdownDocument.Parse("<u>&amp;lt;</u>").ToRtf();

        RtfParagraph paragraph = Assert.Single(document.Paragraphs);
        RtfRun run = Assert.Single(paragraph.Runs);

        Assert.Equal("&lt;", run.Text);
        Assert.NotEqual(OfficeTextDecorationStyle.None, run.UnderlineStyle);
    }

    [Fact]
    public void MarkdownToRtfDocumentOmitsHtmlCommentBlocksByDefault() {
        var options = new MarkdownRtfExportOptions();

        RtfConversionResult<RtfDocument> result = MarkdownDocument.Parse("""
            <!-- hidden -->

            Visible
            """).ConvertToRtfWithEvidence(options);
        RtfDocument document = result.Value;

        RtfParagraph paragraph = Assert.Single(document.Paragraphs);
        Assert.Equal("Visible", paragraph.ToPlainText());
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "MDRTF004");
    }

    [Fact]
    public void MarkdownToRtfDocumentKeepsEntitiesLiteralInsideCodeSpans() {
        RtfDocument document = MarkdownDocument.Parse("`&lt;tag&gt;` &lt;tag&gt;").ToRtf();

        RtfParagraph paragraph = Assert.Single(document.Paragraphs);

        Assert.Contains(paragraph.Runs, run => run.Text == "&lt;tag&gt;" && run.FontId.HasValue);
        Assert.Contains(paragraph.Runs, run => run.Text == " <tag>" && !run.FontId.HasValue);
    }

    [Fact]
    public void MarkdownToRtfDocument_Renders_SoftBreak_As_Space() {
        RtfDocument document = MarkdownDocument.Parse("Alpha\nBeta").ToRtf();

        RtfParagraph paragraph = Assert.Single(document.Paragraphs);

        Assert.Equal("Alpha Beta", paragraph.ToPlainText());
        Assert.DoesNotContain(paragraph.Inlines, inline => inline is RtfBreak);
    }

    [Fact]
    public void MarkdownRtfMarkdownRoundTripKeepsFencedCodeBlocks() {
        string markdown = """
            ```csharp
            # not heading
            - not list
            ```
            """;

        RtfDocument serialized = RtfDocument.Parse(MarkdownDocument.Parse(markdown).ToRtf().ToRtf());
        string roundTripMarkdown = serialized.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");
        CodeBlock code = Assert.IsType<CodeBlock>(Assert.Single(MarkdownDocument.Parse(roundTripMarkdown).Blocks));

        Assert.Contains("```csharp\n# not heading\n- not list\n```", roundTripMarkdown, StringComparison.Ordinal);
        Assert.Equal("csharp", code.Language);
        Assert.Equal("# not heading\n- not list", code.Content);
    }

    [Fact]
    public void MarkdownRtfMarkdownRoundTripKeepsFullFencedCodeInfoString() {
        string markdown = """
            ```c++ title="demo"
            int main() {}
            ```
            """;

        RtfDocument serialized = RtfDocument.Parse(MarkdownDocument.Parse(markdown).ToRtf().ToRtf());
        string roundTripMarkdown = serialized.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");
        CodeBlock code = Assert.IsType<CodeBlock>(Assert.Single(MarkdownDocument.Parse(roundTripMarkdown).Blocks));

        Assert.Contains("```c++ title=\"demo\"", roundTripMarkdown, StringComparison.Ordinal);
        Assert.Equal("c++ title=\"demo\"", code.InfoString);
        Assert.Equal("c++", code.Language);
    }

    [Fact]
    public void MarkdownToRtfDocumentPreservesOrderedStartsNestedListsAndTableInlines() {
        string markdown = """
            5. Parent
               - Child

            | Name | Value |
            | --- | --- |
            | **Bold** | [Link](https://evotec.xyz) |
            """;

        RtfDocument document = MarkdownDocument.Parse(markdown).ToRtf();

        RtfParagraph parent = Assert.Single(document.Paragraphs, paragraph => paragraph.ToPlainText() == "Parent");
        RtfParagraph child = Assert.Single(document.Paragraphs, paragraph => paragraph.ToPlainText() == "Child");
        Assert.Equal(RtfListKind.Decimal, parent.ListKind);
        Assert.Equal(0, parent.ListLevel);
        Assert.Equal(RtfListKind.Bullet, child.ListKind);
        Assert.Equal(1, child.ListLevel);
        RtfListDefinition definition = Assert.Single(document.ListDefinitions, item => item.Id == parent.ListDefinitionId);
        Assert.Equal(5, definition.Levels[0].StartAt);

        RtfTable table = Assert.IsType<RtfTable>(document.Blocks.OfType<RtfTable>().Single());
        Assert.Contains(table.Rows[1].Cells[0].Paragraphs[0].Runs, run => run.Text == "Bold" && run.Bold);
        Assert.Contains(table.Rows[1].Cells[1].Paragraphs[0].Runs, run => run.Text == "Link" && run.Hyperlink != null);
    }

    [Fact]
    public void MarkdownToRtfDocument_Does_Not_Drop_Repeated_List_Item_Paragraph_After_Nested_Block() {
        string markdown = """
            - repeat

              > quote

              repeat
            """;

        RtfDocument document = MarkdownDocument.Parse(markdown).ToRtf();
        var plainText = document.Paragraphs.Select(paragraph => paragraph.ToPlainText()).ToArray();

        Assert.Equal(2, plainText.Count(text => text == "repeat"));
        Assert.Contains("quote", plainText);
    }

    [Fact]
    public void MarkdownToRtfDocumentKeepsNestedListsInSameListDefinition() {
        RtfDocument document = MarkdownDocument.Parse("""
            3. Parent
               - Child
            """).ToRtf();

        RtfParagraph parent = Assert.Single(document.Paragraphs, paragraph => paragraph.ToPlainText() == "Parent");
        RtfParagraph child = Assert.Single(document.Paragraphs, paragraph => paragraph.ToPlainText() == "Child");

        Assert.Equal(parent.ListId, child.ListId);
        Assert.Equal(parent.ListDefinitionId, child.ListDefinitionId);
        Assert.Equal(0, parent.ListLevel);
        Assert.Equal(1, child.ListLevel);
        RtfListDefinition definition = Assert.Single(document.ListDefinitions, item => item.Id == parent.ListDefinitionId);
        Assert.Equal(RtfListKind.Decimal, definition.Levels[0].Kind);
        Assert.Equal(3, definition.Levels[0].StartAt);
        Assert.Equal(RtfListKind.Bullet, definition.Levels[1].Kind);
    }

    [Fact]
    public void MarkdownToRtfDocumentAppliesNestedOrderedStarts() {
        RtfDocument document = MarkdownDocument.Parse("""
            1. Parent
               5. Child
            """).ToRtf();

        RtfParagraph parent = Assert.Single(document.Paragraphs, paragraph => paragraph.ToPlainText() == "Parent");
        RtfParagraph child = Assert.Single(document.Paragraphs, paragraph => paragraph.ToPlainText() == "Child");
        RtfListDefinition parentDefinition = Assert.Single(document.ListDefinitions, item => item.Id == parent.ListDefinitionId);
        RtfListDefinition childDefinition = Assert.Single(document.ListDefinitions, item => item.Id == child.ListDefinitionId);
        RtfListOverride childOverride = Assert.Single(document.ListOverrides, item => item.Id == child.ListId);

        Assert.NotEqual(parent.ListId, child.ListId);
        Assert.NotEqual(parent.ListDefinitionId, child.ListDefinitionId);
        Assert.Equal(1, child.ListLevel);
        Assert.Equal(1, parentDefinition.Levels[0].StartAt);
        Assert.Equal(5, childDefinition.Levels[1].StartAt);
        Assert.Equal(5, childOverride.LevelOverrides[1].StartAt);
    }

    [Fact]
    public void MarkdownToRtfDocumentWritesNoOpOverridesForSkippedListLevels() {
        string rtf = MarkdownDocument.Parse("""
            1. Parent
               5. Child
            """).ToRtf().ToRtf();

        Assert.Contains(@"\listoverridecount0", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\listoverridecount9", rtf, StringComparison.Ordinal);
        Assert.Equal(9, CountOccurrences(rtf, @"{\lfolevel"));
        Assert.Contains(@"{\lfolevel\listoverridestartat1\levelstartat5}", rtf, StringComparison.Ordinal);
    }

    [Fact]
    public void MarkdownToRtfDocumentAppliesTableColumnAlignmentsToCellParagraphs() {
        RtfDocument document = MarkdownDocument.Parse("""
            | Name | Count | Status |
            | :--- | ---: | :---: |
            | Alpha | 42 | Ready |
            """).ToRtf();

        RtfTable table = Assert.IsType<RtfTable>(document.Blocks.OfType<RtfTable>().Single());

        Assert.Equal(OfficeAlignment.Left, table.Rows[1].Cells[0].Paragraphs[0].Alignment);
        Assert.Equal(OfficeAlignment.Right, table.Rows[1].Cells[1].Paragraphs[0].Alignment);
        Assert.Equal(OfficeAlignment.Center, table.Rows[1].Cells[2].Paragraphs[0].Alignment);
    }

    [Fact]
    public void RtfDocumentToMarkdownPreservesTableColumnAlignments() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(2, 2);
        table.Rows[0].RepeatHeader = true;
        table.Rows[0].Cells[0].AddParagraph("Name").Alignment(OfficeAlignment.Center);
        table.Rows[0].Cells[1].AddParagraph("Count").Alignment(OfficeAlignment.Right);
        table.Rows[1].Cells[0].AddParagraph("Alpha").Alignment(OfficeAlignment.Center);
        table.Rows[1].Cells[1].AddParagraph("42").Alignment(OfficeAlignment.Right);

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();
        RtfTable roundTripTable = Assert.IsType<RtfTable>(roundTrip.Blocks.OfType<RtfTable>().Single());

        Assert.Contains("| :---: | ---: |", markdown, StringComparison.Ordinal);
        Assert.Equal(OfficeAlignment.Center, roundTripTable.Rows[1].Cells[0].Paragraphs[0].Alignment);
        Assert.Equal(OfficeAlignment.Right, roundTripTable.Rows[1].Cells[1].Paragraphs[0].Alignment);
    }

    [Fact]
    public void RtfDocumentToMarkdownPreservesTaskListItems() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("[x] Done").List(kind: RtfListKind.Bullet);
        document.AddParagraph("[ ] Todo").List(kind: RtfListKind.Bullet);

        string markdown = document.ToMarkdown().ToMarkdown();
        MarkdownDocument parsed = MarkdownDocument.Parse(markdown);
        UnorderedListBlock list = Assert.IsType<UnorderedListBlock>(Assert.Single(parsed.Blocks));

        Assert.Contains("- [x] Done", markdown, StringComparison.Ordinal);
        Assert.Contains("- [ ] Todo", markdown, StringComparison.Ordinal);
        Assert.True(list.Items[0].IsTask);
        Assert.True(list.Items[0].Checked);
        Assert.True(list.Items[1].IsTask);
        Assert.False(list.Items[1].Checked);
        Assert.Equal("Done", ExtractPlainText(list.Items[0].Content));
        Assert.Equal("Todo", ExtractPlainText(list.Items[1].Content));
    }

    [Fact]
    public void RtfDocumentToMarkdownKeepsTaskMarkerPrefixesLiteralWithoutWhitespace() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("[x]ylophone").List(kind: RtfListKind.Bullet);

        string markdown = document.ToMarkdown().ToMarkdown();
        MarkdownDocument parsed = MarkdownDocument.Parse(markdown);
        UnorderedListBlock list = Assert.IsType<UnorderedListBlock>(Assert.Single(parsed.Blocks));

        Assert.False(list.Items[0].IsTask);
        Assert.Equal("[x]ylophone", ExtractPlainText(list.Items[0].Content));
    }

    [Fact]
    public void RtfDocumentToMarkdownKeepsLiteralBlockMarkersAsText() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("# Heading\n- item\n1. item\n---\nTerm: Definition");

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Contains(@"\# Heading", markdown, StringComparison.Ordinal);
        Assert.Contains(@"\- item", markdown, StringComparison.Ordinal);
        Assert.Contains(@"1\. item", markdown, StringComparison.Ordinal);
        Assert.Contains(@"\---", markdown, StringComparison.Ordinal);
        Assert.Contains("Term&#58; Definition", markdown, StringComparison.Ordinal);
        Assert.All(roundTrip.Paragraphs, paragraph => {
            Assert.Equal(RtfListKind.None, paragraph.ListKind);
            Assert.Null(paragraph.OutlineLevel);
        });
        Assert.Contains(roundTrip.Paragraphs, paragraph => paragraph.ToPlainText().IndexOf("Term: Definition", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void RtfDocumentToMarkdownKeepsLiteralTildeAndHighlightMarkersParseable() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("~~not strike~~ ==not mark==");

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Contains(@"\~\~not strike\~\~", markdown, StringComparison.Ordinal);
        Assert.Contains(@"\=\=not mark\=\=", markdown, StringComparison.Ordinal);
        Assert.Equal("~~not strike~~ ==not mark==", roundTrip.Paragraphs[0].ToPlainText());
        Assert.DoesNotContain(roundTrip.Paragraphs[0].Runs, run => run.Strikethrough || run.DoubleStrikethrough || run.HighlightColorIndex.HasValue);
    }

    [Fact]
    public void RtfDocumentToMarkdownEncodesLiteralEntityAmpersands() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("&lt; &#42;");

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Contains("&amp;lt; &amp;#42;", markdown, StringComparison.Ordinal);
        Assert.Equal("&lt; &#42;", roundTrip.Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void RtfDocumentToMarkdownRoundTripPreservesTableCellHtmlFormatting() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(2, 3);
        table.Rows[0].RepeatHeader = true;
        table.Rows[0].Cells[0].AddParagraph("Under");
        table.Rows[0].Cells[1].AddParagraph("Super");
        table.Rows[0].Cells[2].AddParagraph("Sub");
        table.Rows[1].Cells[0].AddParagraph().AddText("under").UnderlineStyle(OfficeTextDecorationStyle.Single);
        table.Rows[1].Cells[1].AddParagraph().AddText("up").VerticalPosition = RtfVerticalPosition.Superscript;
        table.Rows[1].Cells[2].AddParagraph().AddText("down").VerticalPosition = RtfVerticalPosition.Subscript;

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();
        RtfTable roundTripTable = Assert.IsType<RtfTable>(roundTrip.Blocks.OfType<RtfTable>().Single());

        Assert.Contains("<u>under</u>", markdown, StringComparison.Ordinal);
        Assert.Contains("<sup>up</sup>", markdown, StringComparison.Ordinal);
        Assert.Contains("<sub>down</sub>", markdown, StringComparison.Ordinal);
        Assert.Contains(roundTripTable.Rows[1].Cells[0].Paragraphs[0].Runs, run => run.Text == "under" && run.UnderlineStyle != OfficeTextDecorationStyle.None);
        Assert.Contains(roundTripTable.Rows[1].Cells[1].Paragraphs[0].Runs, run => run.Text == "up" && run.VerticalPosition == RtfVerticalPosition.Superscript);
        Assert.Contains(roundTripTable.Rows[1].Cells[2].Paragraphs[0].Runs, run => run.Text == "down" && run.VerticalPosition == RtfVerticalPosition.Subscript);
    }

    [Theory]
    [InlineData("&lt; &#42;", "&amp;lt; &amp;#42;")]
    [InlineData("&amp;", "&amp;amp;")]
    public void RtfDocumentToMarkdownRoundTripPreservesLiteralEntityTextInTableCells(string literal, string encoded) {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(2, 1);
        table.Rows[0].RepeatHeader = true;
        table.Rows[0].Cells[0].AddParagraph("Value");
        table.Rows[1].Cells[0].AddParagraph(literal);

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();
        RtfTable roundTripTable = Assert.IsType<RtfTable>(roundTrip.Blocks.OfType<RtfTable>().Single());

        Assert.Contains("| " + encoded + " |", markdown, StringComparison.Ordinal);
        Assert.Equal(literal, roundTripTable.Rows[1].Cells[0].Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void RtfDocumentToMarkdownRoundTripPreservesDefinitionLikeTableCellText() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(2, 1);
        table.Rows[0].RepeatHeader = true;
        table.Rows[0].Cells[0].AddParagraph("Value");
        table.Rows[1].Cells[0].AddParagraph("Key: value");

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();
        RtfTable roundTripTable = Assert.IsType<RtfTable>(roundTrip.Blocks.OfType<RtfTable>().Single());

        Assert.Contains("| Key: value |", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain(@"Key\: value", markdown, StringComparison.Ordinal);
        Assert.Equal("Key: value", roundTripTable.Rows[1].Cells[0].Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void MarkdownToRtfDocumentPreservesDefinitionListTermsAndInlineFormatting() {
        RtfDocument document = MarkdownDocument.Parse("Term: **Definition**").ToRtf();

        RtfParagraph paragraph = Assert.Single(document.Paragraphs);
        Assert.Equal("Term: Definition", paragraph.ToPlainText());
        Assert.Contains(paragraph.Runs, run => run.Text == "Definition" && run.Bold);
    }

    [Fact]
    public void MarkdownToRtfDocumentPreservesFootnotesAsNotes() {
        string markdown = """
            Text[^1]

            [^1]: Note **bold**
            """;

        RtfDocument document = MarkdownDocument.Parse(markdown).ToRtf();

        RtfParagraph paragraph = Assert.Single(document.Paragraphs);
        RtfGeneratedText reference = Assert.Single(paragraph.Inlines.OfType<RtfGeneratedText>());
        Assert.NotNull(reference.Note);
        Assert.Equal(RtfNoteKind.Footnote, reference.Note!.Kind);
        Assert.Equal("Note bold", reference.Note.ToPlainText());
        Assert.Contains(reference.Note.Paragraphs[0].Runs, run => run.Text == "bold" && run.Bold);
    }

    [Fact]
    public void MarkdownToRtfDocumentPreservesRecursiveFootnoteReferenceAsText() {
        var options = new MarkdownRtfExportOptions();
        string markdown = """
            Text[^1]

            [^1]: see [^1]
            """;

        RtfConversionResult<RtfDocument> result = MarkdownDocument.Parse(markdown).ConvertToRtfWithEvidence(options);
        RtfDocument document = result.Value;

        RtfGeneratedText reference = Assert.Single(document.Paragraphs[0].Inlines.OfType<RtfGeneratedText>());
        Assert.NotNull(reference.Note);
        Assert.Equal("see [^1]", reference.Note!.ToPlainText());
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "MDRTF020");
    }

    [Fact]
    public void MarkdownToRtfDocumentClearsStaleNestedOrderedStarts() {
        string markdown = """
            1. A
               5. first
            2. B
               1. second
            """;

        RtfDocument serialized = RtfDocument.Parse(MarkdownDocument.Parse(markdown).ToRtf().ToRtf());
        string roundTripMarkdown = serialized.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");

        Assert.Contains("5. first", roundTripMarkdown, StringComparison.Ordinal);
        Assert.Contains("1. second", roundTripMarkdown, StringComparison.Ordinal);
        Assert.DoesNotContain("5. second", roundTripMarkdown, StringComparison.Ordinal);
    }

    [Fact]
    public void MarkdownToRtfDocumentPreservesAdditionalListParagraphsTableHeadersAndEscapedEntities() {
        var list = new UnorderedListBlock();
        var item = ListItem.Text("Lead");
        item.AddAdditionalParagraph(new InlineSequence().Text("Continuation"));
        list.AddItem(item);
        MarkdownDocument markdownDoc = MarkdownDocument.Create();
        markdownDoc.Add(list);

        RtfDocument listDocument = markdownDoc.ToRtf();

        Assert.Contains(listDocument.Paragraphs, paragraph => paragraph.ToPlainText() == "Lead" && paragraph.ListKind == RtfListKind.Bullet);
        Assert.Contains(listDocument.Paragraphs, paragraph => paragraph.ToPlainText() == "Continuation" && paragraph.ListKind == RtfListKind.None);

        RtfDocument tableDocument = MarkdownDocument.Parse("""
            | Name | Value |
            | --- | --- |
            | Alpha | Beta |
            """).ToRtf();
        RtfTable table = Assert.IsType<RtfTable>(tableDocument.Blocks.OfType<RtfTable>().Single());
        Assert.True(table.Rows[0].RepeatHeader);
        string tableRoundTripMarkdown = tableDocument.ToMarkdown().ToMarkdown();
        Assert.Contains("| Name | Value |", tableRoundTripMarkdown, StringComparison.Ordinal);
        Assert.Contains("| --- | --- |", tableRoundTripMarkdown, StringComparison.Ordinal);

        RtfDocument escaped = MarkdownDocument.Parse(@"&amp;lt; &amp;#42;").ToRtf();
        Assert.Equal("&lt; &#42;", escaped.Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void RtfDocumentToMarkdownKeepsOneRowTableParseable() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(1, 1);
        table.Rows[0].Cells[0].AddParagraph("Only row");

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Equal("""
            <!-- OfficeIMO:RTF:HeaderlessSingleRowTable -->
            | Only row |
            """.Replace("\r\n", "\n").Trim(), markdown.Replace("\r\n", "\n").Trim());
        RtfTable roundTripTable = Assert.IsType<RtfTable>(roundTrip.Blocks.OfType<RtfTable>().Single());
        Assert.Single(roundTripTable.Rows);
        Assert.False(roundTripTable.Rows[0].RepeatHeader);
        Assert.Equal("Only row", roundTripTable.Rows[0].Cells[0].Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void MarkdownToRtfDocumentReadsOneRowTableMarkerWhenHtmlBlocksAreDisabled() {
        var options = new MarkdownRtfExportOptions {
            ReaderOptions = new MarkdownLoadOptions {
                HtmlBlocks = false
            }
        };

        RtfDocument document = MarkdownDocument.Parse("""
            <!-- OfficeIMO:RTF:HeaderlessSingleRowTable -->
            | Only row |
            """, options.ReaderOptions).ToRtf(options);

        RtfTable table = Assert.IsType<RtfTable>(document.Blocks.OfType<RtfTable>().Single());
        Assert.Single(table.Rows);
        Assert.False(table.Rows[0].RepeatHeader);
        Assert.Equal("Only row", table.Rows[0].Cells[0].Paragraphs[0].ToPlainText());
        Assert.DoesNotContain(document.Paragraphs, paragraph => paragraph.ToPlainText().IndexOf("OfficeIMO:RTF", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void RtfDocumentToMarkdownIgnoresDisabledListStartOverrides() {
        RtfDocument document = RtfDocument.Create();
        RtfListDefinition definition = document.AddListDefinition(100);
        definition.AddLevel(RtfListKind.Decimal).StartAt = 3;
        RtfListOverride listOverride = document.AddListOverride(7, 100);
        RtfListLevelOverride levelOverride = listOverride.AddLevelOverride();
        levelOverride.OverrideStartAt = false;
        levelOverride.StartAt = 9;
        document.AddParagraph("Three").List(listId: 7, level: 0, kind: RtfListKind.Decimal).ListDefinitionId = 100;

        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.Contains("3. Three", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("9. Three", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocumentToMarkdownDoesNotAbsorbOrdinaryIndentedParagraphAfterList() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Item").List(kind: RtfListKind.Bullet);
        document.AddParagraph("Indented standalone").Indentation(indentStart: OfficeLength.Points(36));

        string markdown = document.ToMarkdown().ToMarkdown();
        MarkdownDocument parsed = MarkdownDocument.Parse(markdown);

        Assert.Collection(parsed.Blocks,
            block => {
                UnorderedListBlock list = Assert.IsType<UnorderedListBlock>(block);
                Assert.Single(list.Items);
                Assert.Empty(list.Items[0].AdditionalParagraphs);
            },
            block => {
                ParagraphBlock paragraph = Assert.IsType<ParagraphBlock>(block);
                Assert.Equal("Indented standalone", ExtractPlainText(paragraph.Inlines));
            });
    }

    [Fact]
    public void RtfMarkdownRoundTripKeepsNestedListChildBlocksInsideListItem() {
        string markdown = """
            - Lead

              > Quoted

              ```
              code
              ```

              | A | B |
              | --- | --- |
              | C | D |

            - Next
            """;

        RtfDocument document = MarkdownDocument.Parse(markdown).ToRtf();
        RtfDocument serialized = RtfDocument.Parse(document.ToRtf());
        string roundTripMarkdown = serialized.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");
        MarkdownDocument parsed = MarkdownDocument.Parse(roundTripMarkdown);
        UnorderedListBlock list = Assert.IsType<UnorderedListBlock>(Assert.Single(parsed.Blocks));

        Assert.Equal(2, list.Items.Count);
        Assert.Equal("Lead", ExtractPlainText(list.Items[0].Content));
        Assert.Equal("Next", ExtractPlainText(list.Items[1].Content));
        Assert.Contains(list.Items[0].AdditionalParagraphs, paragraph => ExtractPlainText(paragraph).IndexOf("Quoted", StringComparison.Ordinal) >= 0);
        Assert.Contains(list.Items[0].AdditionalParagraphs, paragraph => ExtractPlainText(paragraph).IndexOf("code", StringComparison.Ordinal) >= 0);
        Assert.Contains(list.Items[0].AdditionalParagraphs, paragraph => ExtractPlainText(paragraph).IndexOf("| A | B |", StringComparison.Ordinal) >= 0);
        Assert.DoesNotContain(parsed.Blocks.Skip(1), block => block is QuoteBlock || block is TableBlock || block is CodeBlock);
    }

    [Fact]
    public void RtfDocumentToMarkdownConvertsRunAttachedNotesToFootnotes() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph().AddFootnote("1", "Footnote body");
        var options = new RtfMarkdownExportOptions();

        RtfConversionResult<string> result = document.ConvertToMarkdownTextWithEvidence(options);
        string markdown = result.Value.Replace("\r\n", "\n");

        Assert.Contains("<sup>1</sup>[^fn1]", markdown, StringComparison.Ordinal);
        Assert.Contains("[^fn1]: Footnote body", markdown, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "RTFMD015");
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Code == "RTFMD012");
        result.ThrowIfLoss();
    }

    [Fact]
    public void RtfDocumentToMarkdownPreserves_Rich_MultiParagraph_Note_Content() {
        RtfDocument document = RtfDocument.Create();
        var note = new RtfNote(RtfNoteKind.Footnote);
        RtfParagraph first = note.AddParagraph("Rich ");
        first.AddText("bold").Bold();
        first.AddText(" and ");
        first.AddText("link").Hyperlink(new Uri("https://example.test/note"));
        RtfParagraph second = note.AddParagraph("Second ");
        second.AddText("paragraph").Italic();
        document.AddParagraph("Body").AddNoteReference(note, "1");
        var options = new RtfMarkdownExportOptions();

        RtfConversionResult<string> result = document.ConvertToMarkdownTextWithEvidence(options);
        string markdown = result.Value.Replace("\r\n", "\n");
        MarkdownDocument parsed = MarkdownDocument.Parse(markdown);
        FootnoteDefinitionBlock definition = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(parsed.Blocks, block => block is FootnoteDefinitionBlock));

        Assert.Contains("[^fn1]: Rich **bold** and [link](https://example.test/note)", markdown, StringComparison.Ordinal);
        Assert.Contains("Second *paragraph*", markdown, StringComparison.Ordinal);
        Assert.Equal(2, definition.ParagraphBlocks.Count);
        Assert.DoesNotContain(result.Report.NativeDiagnostics, diagnostic => diagnostic.Action == RtfConversionAction.Omitted || diagnostic.Action == RtfConversionAction.Flattened);
        result.ThrowIfLoss();
    }

    [Fact]
    public void RtfDocumentToMarkdownOmitsNotesAttachedToHiddenRuns() {
        RtfDocument document = RtfDocument.Create();
        RtfRun hiddenReference = document.AddParagraph().AddFootnote("1", "Hidden footnote body");
        hiddenReference.Hidden = true;

        string markdown = document.ToMarkdown(new RtfMarkdownExportOptions { IncludeHiddenText = false }).ToMarkdown();

        Assert.DoesNotContain("fn1", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden footnote body", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocumentToMarkdownReportsGeneratedTextWithoutFallback() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph().AddPageNumber();
        var options = new RtfMarkdownExportOptions();

        RtfConversionResult<string> result = document.ConvertToMarkdownTextWithEvidence(options);
        string markdown = result.Value;

        Assert.Contains("RTF generated text omitted", markdown, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "RTFMD013");
    }

    [Fact]
    public void RtfDocumentToMarkdownReportsHeaderFooterOmission() {
        RtfDocument document = RtfDocument.Create();
        document.AddHeader().AddParagraph("Header");
        document.AddFooter().AddParagraph("Footer");
        document.AddParagraph("Body");
        var options = new RtfMarkdownExportOptions();

        RtfConversionResult<string> result = document.ConvertToMarkdownTextWithEvidence(options);
        string markdown = result.Value;

        Assert.Contains("Body", markdown, StringComparison.Ordinal);
        Assert.Contains("RTF header/footer content omitted", markdown, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "RTFMD014");
    }

    [Fact]
    public void RtfDocumentToMarkdown_Reports_Run_And_Paragraph_Formatting_That_Cannot_Be_Represented() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.Alignment = OfficeAlignment.Justify;
        paragraph.SpaceAfterTwips = 240;
        paragraph.KeepWithNext = true;
        RtfRun run = paragraph.AddText("Premium text");
        run.FontSize = OfficeLength.Points(18);
        run.ForegroundColorIndex = 1;
        run.Shadow = true;
        run.CharacterSpacingTwips = 20;

        RtfConversionResult<string> result = document.ConvertToMarkdownTextWithEvidence();

        Assert.Contains("Premium text", result.Value, StringComparison.Ordinal);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "RTFMD021" &&
            diagnostic.Action == RtfConversionAction.Flattened);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "RTFMD022" &&
            diagnostic.Action == RtfConversionAction.Flattened);
        Assert.True(result.HasLoss);
    }

    [Fact]
    public void RtfDocumentToMarkdownReportsIncludedHiddenTextAsVisibilityFlattening() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph().AddText("Hidden").Hidden();

        RtfConversionResult<string> result = document.ConvertToMarkdownTextWithEvidence(new RtfMarkdownExportOptions {
            IncludeHiddenText = true
        });

        Assert.Contains("Hidden", result.Value, StringComparison.Ordinal);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "RTFMD021" &&
            diagnostic.Action == RtfConversionAction.Flattened &&
            diagnostic.Feature != null && diagnostic.Feature.IndexOf("hidden-visibility", StringComparison.Ordinal) >= 0);
        Assert.True(result.HasLoss);
    }

    [Fact]
    public void RtfDocumentToMarkdownUsesParseStableInlineOmissionMarker() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph("Before ");
        paragraph.AddObject(RtfObjectKind.Embedded, new byte[] { 1, 2 });
        paragraph.AddText(" after");

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.DoesNotContain("<!-- RTF object inline omitted", markdown, StringComparison.Ordinal);
        Assert.Contains("\\[RTF object inline omitted\\]", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("<!--", roundTrip.Paragraphs[0].ToPlainText(), StringComparison.Ordinal);
        Assert.Contains("[RTF object inline omitted]", roundTrip.Paragraphs[0].ToPlainText(), StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocumentToMarkdownKeepsMixedKindNestedListTogether() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Parent").List(listId: 7, level: 0, kind: RtfListKind.Decimal);
        document.AddParagraph("Child").List(listId: 7, level: 1, kind: RtfListKind.Bullet);
        document.AddParagraph("Next").List(listId: 7, level: 0, kind: RtfListKind.Decimal);

        string markdown = document.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Contains("1. Parent\n   - Child\n2. Next", markdown, StringComparison.Ordinal);
        Assert.Contains(roundTrip.Paragraphs, paragraph => paragraph.ToPlainText() == "Parent" && paragraph.ListKind == RtfListKind.Decimal && paragraph.ListLevel == 0);
        Assert.Contains(roundTrip.Paragraphs, paragraph => paragraph.ToPlainText() == "Child" && paragraph.ListKind == RtfListKind.Bullet && paragraph.ListLevel == 1);
        Assert.Contains(roundTrip.Paragraphs, paragraph => paragraph.ToPlainText() == "Next" && paragraph.ListKind == RtfListKind.Decimal && paragraph.ListLevel == 0);
    }

    [Fact]
    public void RtfDocumentToMarkdownSplitsRestartedNestedOrderedLists() {
        RtfDocument document = RtfDocument.Create();
        RtfListDefinition parentDefinition = document.AddListDefinition(100);
        parentDefinition.AddLevel(RtfListKind.Decimal).StartAt = 1;
        document.AddListOverride(10, 100);
        RtfListDefinition firstChildDefinition = document.AddListDefinition(200);
        firstChildDefinition.AddLevel(RtfListKind.Decimal).StartAt = 1;
        firstChildDefinition.AddLevel(RtfListKind.Decimal).StartAt = 5;
        document.AddListOverride(20, 200);
        RtfListDefinition secondChildDefinition = document.AddListDefinition(300);
        secondChildDefinition.AddLevel(RtfListKind.Decimal).StartAt = 1;
        secondChildDefinition.AddLevel(RtfListKind.Decimal).StartAt = 1;
        document.AddListOverride(30, 300);

        document.AddParagraph("Parent A").List(listId: 10, level: 0, kind: RtfListKind.Decimal).ListDefinitionId = 100;
        document.AddParagraph("Five").List(listId: 20, level: 1, kind: RtfListKind.Decimal).ListDefinitionId = 200;
        document.AddParagraph("Parent B").List(listId: 10, level: 0, kind: RtfListKind.Decimal).ListDefinitionId = 100;
        document.AddParagraph("One").List(listId: 30, level: 1, kind: RtfListKind.Decimal).ListDefinitionId = 300;

        string markdown = document.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");

        Assert.Contains("1. Parent A\n\n   5. Five\n2. Parent B\n   1. One", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("   6. One", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocumentToMarkdownResolvesManyDistinctListIdsWithoutRepeatedTableScans() {
        const int listCount = 1024;
        RtfDocument document = RtfDocument.Create();
        for (int index = 1; index <= listCount; index++) {
            int definitionId = 10_000 + index;
            RtfListDefinition definition = document.AddListDefinition(definitionId);
            definition.AddLevel(RtfListKind.Decimal).StartAt = index;
            document.AddListOverride(index, definitionId);
            document.AddParagraph("Item " + index)
                .List(listId: index, level: 0, kind: RtfListKind.Decimal)
                .ListDefinitionId = definitionId;
        }

        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.Contains("1. Item 1", markdown, StringComparison.Ordinal);
        Assert.Contains(listCount + ") Item " + listCount, markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocumentToMarkdownPreservesListStartsAndDoesNotPromoteDataRows() {
        RtfDocument document = RtfDocument.Create();
        RtfListDefinition definition = document.AddListDefinition(100);
        definition.AddLevel(RtfListKind.Decimal).StartAt = 5;
        document.AddListOverride(3, 100);
        document.AddParagraph("Five").List(listId: 3, level: 0, kind: RtfListKind.Decimal).ListDefinitionId = 100;
        document.AddParagraph("Six").List(listId: 3, level: 0, kind: RtfListKind.Decimal).ListDefinitionId = 100;
        document.AddParagraph("Restart").List(listId: 4, level: 0, kind: RtfListKind.Decimal);

        RtfTable table = document.AddTable(2, 1);
        table.Rows[0].Cells[0].AddParagraph("Data one");
        table.Rows[1].Cells[0].AddParagraph("Data two");

        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.Contains("5. Five", markdown, StringComparison.Ordinal);
        Assert.Contains("6. Six", markdown, StringComparison.Ordinal);
        Assert.Contains("1) Restart", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("| --- |", markdown, StringComparison.Ordinal);
        Assert.Contains("| Data one |", markdown, StringComparison.Ordinal);
        Assert.Contains("| Data two |", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocumentToMarkdownEncodesSpacedHyperlinkDestinations() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph().AddText("file").Hyperlink(new Uri("docs/My File.docx", UriKind.Relative));

        string markdown = document.ToMarkdown().ToMarkdown();
        RtfDocument roundTrip = MarkdownDocument.Parse(markdown).ToRtf();

        Assert.Contains("[file](docs/My%20File.docx)", markdown, StringComparison.Ordinal);
        Assert.Contains(roundTrip.Paragraphs[0].Runs, run => run.Text == "file" && run.Hyperlink != null);
    }

    [Fact]
    public void RtfDocumentToMarkdownEncodesFactoryImagePaths() {
        RtfDocument document = RtfDocument.Create();
        document.AddImage(new byte[] { 0x89, 0x50 }, options: new RtfImageOptions { Format = OfficeImageFormat.Png }).AltText = "Logo";
        var options = new RtfMarkdownExportOptions {
            ImagePathFactory = (_, _) => "images/My File.png"
        };

        string markdown = document.ToMarkdown(options).ToMarkdown();
        MarkdownDocument parsed = MarkdownDocument.Parse(markdown);
        ImageBlock image = Assert.IsType<ImageBlock>(Assert.Single(parsed.Blocks));

        Assert.Contains("![Logo](images/My%20File.png)", markdown, StringComparison.Ordinal);
        Assert.Equal("images/My%20File.png", image.Path);
    }

    [Fact]
    public void RtfDocumentToMarkdownExportsBlockAndInlineImagePayloads() {
        RtfDocument document = RtfDocument.Create();
        RtfImage block = document.AddImage(new byte[] { 0x89, 0x50 }, options: new RtfImageOptions { Format = OfficeImageFormat.Png });
        RtfImage inline = document.AddParagraph().AddImage(new byte[] { 0xFF, 0xD8 }, options: new RtfImageOptions { Format = OfficeImageFormat.Jpeg });
        var exported = new List<(RtfImage Image, int Index, string Path)>();
        var options = new RtfMarkdownExportOptions {
            ImagePathFactory = (image, index) => "media/image " + index + "." + image.Format.ToString().ToLowerInvariant(),
            ImageExporter = (image, index, path) => exported.Add((image, index, path))
        };

        string markdown = document.ToMarkdown(options).ToMarkdown();

        Assert.Equal(2, exported.Count);
        Assert.Equal((block, 0, "media/image 0.png"), exported[0]);
        Assert.Equal((inline, 1, "media/image 1.jpeg"), exported[1]);
        Assert.Contains("media/image%200.png", markdown, StringComparison.Ordinal);
        Assert.Contains("media/image%201.jpeg", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocumentToMarkdownReportsOnlyPicturesTheMarkdownLosesOrChanges() {
        string payload = BitConverter.ToString(OfficePngWriter.Encode(new OfficeRasterImage(20, 10, OfficeColor.Red))).Replace("-", string.Empty);
        string own = Picture(@"\picwgoal300\pichgoal150"), enlarged = Picture(@"\picwgoal1500\pichgoal750");
        int saved = 0;
        var saving = new RtfMarkdownExportOptions { LossPolicy = OfficeLossPolicy.Fail, ImageExporter = (_, _, _) => saved++ };

        // Only a picture in its own paragraph can state a size in Markdown.
        string markdown = Load(enlarged + @"\par Text " + own + @"\par").ToMarkdown(saving).ToMarkdown();

        Assert.Equal(2, saved);
        Assert.Contains("{width=100 height=50}", markdown, StringComparison.Ordinal);
        Load(@"\sl-240\slmult1 Single spacing\par").ToMarkdown(saving);
        AssertLoss(@"\sl-240\slmult0 Exact line height", saving);
        AssertLoss("Text " + enlarged, saving);
        AssertLoss("Text " + Picture(@"\piccropl150"), saving);
        AssertLoss(Picture(@"\picscalex0"), saving);
        AssertLoss(Picture(@"\picwgoal2000000000\picscalex1000000000"), saving);
        AssertLoss(own, new RtfMarkdownExportOptions { LossPolicy = OfficeLossPolicy.Fail });

        // A scale without a size applies to the picture's own size.
        RtfDocument scaled = RtfDocument.Create();
        scaled.AddImage(OfficePngWriter.Encode(new OfficeRasterImage(20, 10, OfficeColor.Red))).ScaleXPercent = 200;
        Assert.Contains("{width=40 height=10}", scaled.ToMarkdown(saving).ToMarkdown(), StringComparison.Ordinal);

        // A metafile states its own size in hundredths of a millimeter.
        Assert.Contains("{width=192 height=48}", Load(@"{\pict\wmetafile8\picw2540\pich1270\picscalex200 0102}\par").ToMarkdown(saving).ToMarkdown(), StringComparison.Ordinal);

        // A bitmap states its size only in its own header, and an unknown own size can't be matched.
        string bitmap = "28000000" + "14000000" + "0A000000" + "01001800" + new string('0', 48);
        Load(@"Text {\pict\dibitmap0\picwgoal300\pichgoal150 " + bitmap + @"}\par").ToMarkdown(saving);
        AssertLoss(@"Text {\pict\dibitmap0\picwgoal1500\pichgoal750 " + bitmap + "}", saving);
        AssertLoss(@"Text {\pict\dibitmap0\picwgoal300\pichgoal150 0102}", saving);

        string Picture(string size) => @"{\pict\pngblip\picw20\pich10" + size + " " + payload + "}";
        static RtfDocument Load(string body) => RtfDocument.Load(new MemoryStream(System.Text.Encoding.ASCII.GetBytes(@"{\rtf1\ansi " + body + "}")));
        static void AssertLoss(string body, RtfMarkdownExportOptions options) =>
            Assert.ThrowsAny<OfficeConversionException>(() => Load(body + @"\par").ToMarkdown(options));
    }

    [Fact]
    public void ReusingOptionsDoesNotLeakDiagnosticsAcrossConversions() {
        var options = new MarkdownRtfExportOptions();

        RtfConversionResult<RtfDocument> lossy = MarkdownDocument.Parse("![Logo](logo.png)").ConvertToRtfWithEvidence(options);
        RtfConversionResult<RtfDocument> clean = MarkdownDocument.Parse("Plain text").ConvertToRtfWithEvidence(options);

        Assert.Contains(lossy.Report.Diagnostics, diagnostic => diagnostic.Code == "MDRTF003");
        Assert.Empty(clean.Report.Diagnostics);
    }

    private static string ExtractPlainText(IPlainTextMarkdownInline inline) {
        var builder = new System.Text.StringBuilder();
        inline.AppendPlainText(builder);
        return builder.ToString();
    }

    private static int CountOccurrences(string value, string needle) {
        int count = 0;
        int index = 0;
        while ((index = value.IndexOf(needle, index, StringComparison.Ordinal)) >= 0) {
            count++;
            index += needle.Length;
        }

        return count;
    }
}
