using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class MarkdownTranscriptPreparationTests {
    [Fact]
    public void CreateIntelligenceXTranscriptReaderOptions_Composes_Transcript_Normalization_And_Optional_Document_Transforms() {
        var preserved = MarkdownTranscriptPreparation.CreateIntelligenceXTranscriptReaderOptions(
            preservesGroupedDefinitionLikeParagraphs: true);
        var flattened = MarkdownTranscriptPreparation.CreateIntelligenceXTranscriptReaderOptions(
            preservesGroupedDefinitionLikeParagraphs: false,
            visualFenceLanguageMode: MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence);
        var expectedNormalization = MarkdownInputNormalizationPresets.CreateIntelligenceXTranscript();

        Assert.NotNull(preserved.InputNormalization);
        AssertInputNormalizationMatches(expectedNormalization, preserved.InputNormalization!);
        Assert.True(preserved.PreferNarrativeSingleLineDefinitions);
        Assert.Contains(preserved.DocumentTransforms, transform => transform is MarkdownIntelligenceXCachedToolEvidenceMarkerTransform);
        Assert.Contains(preserved.DocumentTransforms, transform => transform is MarkdownIntelligenceXLegacyToolHeadingTransform);
        Assert.DoesNotContain(preserved.DocumentTransforms, transform => transform is MarkdownSimpleDefinitionListParagraphTransform);
        Assert.DoesNotContain(preserved.DocumentTransforms, transform => transform is MarkdownJsonVisualCodeBlockTransform);

        Assert.NotNull(flattened.InputNormalization);
        AssertInputNormalizationMatches(expectedNormalization, flattened.InputNormalization!);
        Assert.True(flattened.PreferNarrativeSingleLineDefinitions);
        Assert.Contains(flattened.DocumentTransforms, transform => transform is MarkdownIntelligenceXCachedToolEvidenceMarkerTransform);
        Assert.Contains(flattened.DocumentTransforms, transform => transform is MarkdownIntelligenceXLegacyToolHeadingTransform);
        Assert.Contains(flattened.DocumentTransforms, transform => transform is MarkdownSimpleDefinitionListParagraphTransform);
        Assert.Contains(flattened.DocumentTransforms, transform =>
            transform is MarkdownJsonVisualCodeBlockTransform visual
            && visual.LanguageMode == MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence);
    }

    [Fact]
    public void CreateIntelligenceXTranscriptReaderOptions_Can_Compose_On_Portable_Profile_Without_Losing_Transcript_Normalization() {
        var options = MarkdownTranscriptPreparation.CreateIntelligenceXTranscriptReaderOptions(
            readerProfile: MarkdownProfile.Portable,
            preservesGroupedDefinitionLikeParagraphs: true);
        var expectedNormalization = MarkdownInputNormalizationPresets.CreateIntelligenceXTranscript();

        Assert.NotNull(options.InputNormalization);
        AssertInputNormalizationMatches(expectedNormalization, options.InputNormalization!);
        Assert.False(options.Callouts);
        Assert.False(options.TaskLists);
        Assert.False(options.TocPlaceholders);
        Assert.False(options.Footnotes);
        Assert.False(options.AutolinkUrls);
        Assert.False(options.AutolinkWwwUrls);
        Assert.False(options.AutolinkEmails);
        Assert.True(options.PreferNarrativeSingleLineDefinitions);
    }

    [Fact]
    public void ApplyIntelligenceXTranscriptReaderContract_Upgrades_Existing_ReaderOptions_InPlace() {
        var options = new MarkdownLoadOptions {
            HtmlBlocks = false,
            InlineHtml = true,
            DisallowFileUrls = true,
            AllowDataUrls = false,
            AllowProtocolRelativeUrls = false,
            RestrictUrlSchemes = true,
            AllowedUrlSchemes = new[] { "http", "https", "mailto" }
        };

        MarkdownTranscriptPreparation.ApplyIntelligenceXTranscriptReaderContract(
            options,
            preservesGroupedDefinitionLikeParagraphs: false,
            visualFenceLanguageMode: MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence);

        var expectedNormalization = MarkdownInputNormalizationPresets.CreateIntelligenceXTranscript();
        Assert.NotNull(options.InputNormalization);
        AssertInputNormalizationMatches(expectedNormalization, options.InputNormalization!);
        Assert.True(options.PreferNarrativeSingleLineDefinitions);
        Assert.False(options.HtmlBlocks);
        Assert.True(options.InlineHtml);
        Assert.True(options.DisallowFileUrls);
        Assert.False(options.AllowDataUrls);
        Assert.False(options.AllowProtocolRelativeUrls);
        Assert.True(options.RestrictUrlSchemes);
        Assert.Contains(options.DocumentTransforms, transform => transform is MarkdownIntelligenceXCachedToolEvidenceMarkerTransform);
        Assert.Contains(options.DocumentTransforms, transform => transform is MarkdownIntelligenceXLegacyToolHeadingTransform);
        Assert.Contains(options.DocumentTransforms, transform => transform is MarkdownSimpleDefinitionListParagraphTransform);
        Assert.Contains(options.DocumentTransforms, transform =>
            transform is MarkdownJsonVisualCodeBlockTransform visual
            && visual.LanguageMode == MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence);
    }

    [Fact]
    public void TranscriptExport_PromotesLegacyToolHeadings_And_UpgradesLegacyVisualPayloads() {
        const string markdown = """
            ix:cached-tool-evidence:v1

            Recent evidence:
            - eventlog_top_events: ### Top 30 recent events (preview)

            #### ad_environment_discover
            ### Active Directory: Environment Discovery

            ```json
            {"nodes":[{"id":"A","label":"Forest: ad.evotec.xyz"}],"edges":[{"source":"A","target":"B","label":"contains"}]}
            ```
            """;

        var prepared = MarkdownTranscriptExport.ToMarkdown(markdown)
            .Replace("\r\n", "\n");

        Assert.DoesNotContain("cached-tool-evidence", prepared, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("eventlog_top_events:", prepared, StringComparison.Ordinal);
        Assert.DoesNotContain("#### ad_environment_discover", prepared, StringComparison.Ordinal);
        Assert.Contains("Top 30 recent events", prepared, StringComparison.Ordinal);
        Assert.Contains("### Active Directory: Environment Discovery", prepared, StringComparison.Ordinal);
        Assert.Contains("```ix-network", prepared, StringComparison.Ordinal);
    }

    [Fact]
    public void TranscriptExport_Can_Emit_Generic_Semantic_Visual_Fence_Languages() {
        const string markdown = """
            ix:cached-tool-evidence:v1

            ```json
            {"type":"bar","data":{"labels":["A"],"datasets":[{"label":"Count","data":[1]}]}}
            ```

            ```json
            {"nodes":[{"id":"A","label":"Forest: ad.evotec.xyz"}],"edges":[{"source":"A","target":"B","label":"contains"}]}
            ```

            ```json
            {"kind":"ix_tool_dataview_v1","rows":[["Server","Fails"],["AD0","0"]]}
            ```
            """;

        var prepared = MarkdownTranscriptExport.ToMarkdown(
                markdown,
                MarkdownVisualFenceLanguageMode.GenericSemanticFence)
            .Replace("\r\n", "\n");

        Assert.DoesNotContain("cached-tool-evidence", prepared, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("```chart", prepared, StringComparison.Ordinal);
        Assert.Contains("```network", prepared, StringComparison.Ordinal);
        Assert.Contains("```dataview", prepared, StringComparison.Ordinal);
        Assert.DoesNotContain("```ix-chart", prepared, StringComparison.Ordinal);
        Assert.DoesNotContain("```ix-network", prepared, StringComparison.Ordinal);
        Assert.DoesNotContain("```ix-dataview", prepared, StringComparison.Ordinal);
    }

    [Fact]
    public void TranscriptDocument_Can_Parse_Transcript_Artifacts_Via_Shared_Reader_Contract() {
        const string markdown = """
            1) First check
            2) Second check
            """;

        var document = ParseTranscript(markdown);
        var list = Assert.IsType<OrderedListBlock>(Assert.Single(document.Blocks));

        Assert.Equal(2, list.Items.Count);
        Assert.Equal("First check", list.Items[0].Content.RenderMarkdown());
        Assert.Equal("Second check", list.Items[1].Content.RenderMarkdown());
    }

    [Fact]
    public void TranscriptDocument_Can_Upgrade_Legacy_Visual_Json_Via_Shared_Reader_Contract() {
        const string markdown = """
            ```json
            {"type":"bar","data":{"labels":["A"],"datasets":[{"label":"Count","data":[1]}]}}
            ```
            """;

        var document = ParseTranscript(
            markdown,
            visualFenceLanguageMode: MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence);
        var block = Assert.IsType<SemanticFencedBlock>(Assert.Single(document.Blocks));

        Assert.Equal(MarkdownSemanticKinds.Chart, block.SemanticKind);
        Assert.Equal("ix-chart", block.Language);
    }

    [Fact]
    public void TranscriptDocument_Optionally_Flattens_Grouped_Definitions_Via_Ast() {
        const string markdown = """
            Status: healthy
            Impact: none
            """;

        var preserved = ParseTranscript(
            markdown,
            preservesGroupedDefinitionLikeParagraphs: true);
        var repaired = ParseTranscript(
            markdown,
            preservesGroupedDefinitionLikeParagraphs: false);

        Assert.IsType<DefinitionListBlock>(Assert.Single(preserved.Blocks));
        Assert.Collection(repaired.Blocks,
            block => Assert.Equal("Status: healthy", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
            block => Assert.Equal("Impact: none", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()));
    }

    [Fact]
    public void TranscriptDocument_Can_Compose_Definition_Compatibility_And_Visual_Upgrade() {
        const string markdown = """
            Status: healthy
            Impact: none

            ```json
            {"type":"bar","data":{"labels":["A"],"datasets":[{"label":"Count","data":[1]}]}}
            ```
            """;

        var document = ParseTranscript(
            markdown,
            preservesGroupedDefinitionLikeParagraphs: false,
            visualFenceLanguageMode: MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence);

        Assert.Collection(document.Blocks,
            block => Assert.Equal("Status: healthy", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
            block => Assert.Equal("Impact: none", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
            block => {
                var visual = Assert.IsType<SemanticFencedBlock>(block);
                Assert.Equal(MarkdownSemanticKinds.Chart, visual.SemanticKind);
                Assert.Equal("ix-chart", visual.Language);
            });
    }

    private static MarkdownDocument ParseTranscript(
        string markdown,
        bool preservesGroupedDefinitionLikeParagraphs = true,
        MarkdownVisualFenceLanguageMode? visualFenceLanguageMode = null) =>
        MarkdownDocument.Parse(markdown, MarkdownTranscriptPreparation.CreateIntelligenceXTranscriptReaderOptions(
            preservesGroupedDefinitionLikeParagraphs: preservesGroupedDefinitionLikeParagraphs,
            visualFenceLanguageMode: visualFenceLanguageMode));

    private static void AssertInputNormalizationMatches(
        MarkdownInputNormalizationOptions expected,
        MarkdownInputNormalizationOptions actual) {
        Assert.Equal(expected.NormalizeZeroWidthSpacingArtifacts, actual.NormalizeZeroWidthSpacingArtifacts);
        Assert.Equal(expected.NormalizeEmojiWordJoins, actual.NormalizeEmojiWordJoins);
        Assert.Equal(expected.NormalizeCompactNumberedChoiceBoundaries, actual.NormalizeCompactNumberedChoiceBoundaries);
        Assert.Equal(expected.NormalizeSentenceCollapsedBullets, actual.NormalizeSentenceCollapsedBullets);
        Assert.Equal(expected.NormalizeSoftWrappedStrongSpans, actual.NormalizeSoftWrappedStrongSpans);
        Assert.Equal(expected.NormalizeInlineCodeSpanLineBreaks, actual.NormalizeInlineCodeSpanLineBreaks);
        Assert.Equal(expected.NormalizeEscapedInlineCodeSpans, actual.NormalizeEscapedInlineCodeSpans);
        Assert.Equal(expected.NormalizeTightStrongBoundaries, actual.NormalizeTightStrongBoundaries);
        Assert.Equal(expected.NormalizeTightArrowStrongBoundaries, actual.NormalizeTightArrowStrongBoundaries);
        Assert.Equal(expected.NormalizeBrokenStrongArrowLabels, actual.NormalizeBrokenStrongArrowLabels);
        Assert.Equal(expected.NormalizeWrappedSignalFlowStrongRuns, actual.NormalizeWrappedSignalFlowStrongRuns);
        Assert.Equal(expected.NormalizeSignalFlowLabelSpacing, actual.NormalizeSignalFlowLabelSpacing);
        Assert.Equal(expected.NormalizeCollapsedMetricChains, actual.NormalizeCollapsedMetricChains);
        Assert.Equal(expected.NormalizeHostLabelBulletArtifacts, actual.NormalizeHostLabelBulletArtifacts);
        Assert.Equal(expected.NormalizeTightColonSpacing, actual.NormalizeTightColonSpacing);
        Assert.Equal(expected.NormalizeHeadingListBoundaries, actual.NormalizeHeadingListBoundaries);
        Assert.Equal(expected.NormalizeCompactStrongLabelListBoundaries, actual.NormalizeCompactStrongLabelListBoundaries);
        Assert.Equal(expected.NormalizeCompactHeadingBoundaries, actual.NormalizeCompactHeadingBoundaries);
        Assert.Equal(expected.NormalizeStandaloneHashHeadingSeparators, actual.NormalizeStandaloneHashHeadingSeparators);
        Assert.Equal(expected.NormalizeBrokenTwoLineStrongLeadIns, actual.NormalizeBrokenTwoLineStrongLeadIns);
        Assert.Equal(expected.NormalizeColonListBoundaries, actual.NormalizeColonListBoundaries);
        Assert.Equal(expected.NormalizeCompactFenceBodyBoundaries, actual.NormalizeCompactFenceBodyBoundaries);
        Assert.Equal(expected.NormalizeLooseStrongDelimiters, actual.NormalizeLooseStrongDelimiters);
        Assert.Equal(expected.NormalizeOrderedListMarkerSpacing, actual.NormalizeOrderedListMarkerSpacing);
        Assert.Equal(expected.NormalizeOrderedListParenMarkers, actual.NormalizeOrderedListParenMarkers);
        Assert.Equal(expected.NormalizeOrderedListCaretArtifacts, actual.NormalizeOrderedListCaretArtifacts);
        Assert.Equal(expected.NormalizeCollapsedOrderedListBoundaries, actual.NormalizeCollapsedOrderedListBoundaries);
        Assert.Equal(expected.NormalizeOrderedListStrongDetailClosures, actual.NormalizeOrderedListStrongDetailClosures);
        Assert.Equal(expected.NormalizeTightParentheticalSpacing, actual.NormalizeTightParentheticalSpacing);
        Assert.Equal(expected.NormalizeNestedStrongDelimiters, actual.NormalizeNestedStrongDelimiters);
        Assert.Equal(expected.NormalizeDanglingTrailingStrongListClosers, actual.NormalizeDanglingTrailingStrongListClosers);
        Assert.Equal(expected.NormalizeMetricValueStrongRuns, actual.NormalizeMetricValueStrongRuns);
    }
}
