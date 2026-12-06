using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

public class Markdown_Reader_Syntax_Tests {
    [Fact]
    public void Paragraph_RawInlineHtml_Preserves_Source_LineBreaks_Inside_Tag() {
        var doc = OfficeIMO.Markdown.MarkdownDocument.Parse("<a href=\"foo  \nbar\">x</a>");

        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(doc.Blocks));
        Assert.Equal("<a href=\"foo  \nbar\">x</a>", paragraph.Inlines.RenderMarkdown());
    }

    [Fact]
    public void Paragraph_Literal_Html_Uses_Soft_Line_Break_When_InlineHtml_Disabled() {
        var options = new MarkdownLoadOptions { InlineHtml = false };

        var doc = OfficeIMO.Markdown.MarkdownDocument.Parse("<a\nhref=\"/\">x</a>", options);

        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(doc.Blocks));
        Assert.Equal("<a href=\"/\">x</a>", paragraph.Inlines.RenderMarkdown());
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_TopLevel_Block_Kinds_And_Spans() {
        var markdown = """
# Title

Paragraph text
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Equal(MarkdownSyntaxKind.Document, result.SyntaxTree.Kind);
        Assert.NotNull(result.SyntaxTree.SourceSpan);
        Assert.Equal(1, result.SyntaxTree.SourceSpan!.Value.StartLine);
        Assert.Equal(3, result.SyntaxTree.SourceSpan!.Value.EndLine);
        Assert.Equal(2, result.SyntaxTree.Children.Count);

        var heading = result.SyntaxTree.Children[0];
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.NotNull(heading.SourceSpan);
        Assert.Equal(1, heading.SourceSpan!.Value.StartLine);
        Assert.Equal(1, heading.SourceSpan!.Value.EndLine);
        Assert.Equal(1, heading.SourceSpan!.Value.StartColumn);
        Assert.Equal(7, heading.SourceSpan!.Value.EndColumn);
        Assert.Equal("Title", heading.Literal);

        var paragraph = result.SyntaxTree.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.NotNull(paragraph.SourceSpan);
        Assert.Equal(3, paragraph.SourceSpan!.Value.StartLine);
        Assert.Equal(3, paragraph.SourceSpan!.Value.EndLine);
        Assert.Equal(1, paragraph.SourceSpan!.Value.StartColumn);
        Assert.Equal(14, paragraph.SourceSpan!.Value.EndColumn);
        Assert.Equal("Paragraph text", paragraph.Literal);
    }

    [Fact]
    public void ParseProjectionWithBlockSpans_Matches_FullParse_ProjectionContract() {
        const string markdown = """
# Title

Paragraph text

| Name | Value |
| --- | ---: |
| Alpha | 1 |
""";

        var projection = OfficeIMO.Markdown.MarkdownReader.ParseProjectionWithBlockSpans(markdown);
        var full = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics(markdown).Document;

        Assert.Equal(
            full.Blocks.Select(static block => block.RenderMarkdown()),
            projection.Blocks.Select(static block => block.RenderMarkdown()));
        Assert.Equal(
            full.Blocks.Cast<MarkdownObject>().Select(static block => block.SourceSpan),
            projection.Blocks.Cast<MarkdownObject>().Select(static block => block.SourceSpan));

        var fullTable = Assert.IsType<TableBlock>(full.Blocks[2]);
        var projectedTable = Assert.IsType<TableBlock>(projection.Blocks[2]);
        Assert.Equal(fullTable.Headers, projectedTable.Headers);
        Assert.Equal(fullTable.Rows, projectedTable.Rows);
        Assert.Null(projectedTable.StructuredHeaders);
        Assert.Null(projectedTable.StructuredRows);
    }

    [Fact]
    public void ParseProjectionWithBlockSpans_Uses_FullParse_When_DocumentTransforms_Are_Configured() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteFirstParagraphTransform("rewritten"));

        var projection = OfficeIMO.Markdown.MarkdownReader.ParseProjectionWithBlockSpans("original", options);

        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(projection.Blocks));
        Assert.Equal("rewritten", ((IMarkdownBlock)paragraph).RenderMarkdown());
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 8), paragraph.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Handles_Mixed_Line_Endings_Without_Trailing_Newline() {
        const string markdown = "# Title\r\n\r\nParagraph one\r\rSecond para";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Equal(3, result.SyntaxTree.Children.Count);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 5, 11), result.SyntaxTree.SourceSpan);

        var heading = result.SyntaxTree.Children[0];
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 7), heading.SourceSpan);

        var firstParagraph = result.SyntaxTree.Children[1];
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 13), firstParagraph.SourceSpan);

        var secondParagraph = result.SyntaxTree.Children[2];
        Assert.Equal(new MarkdownSourceSpan(5, 1, 5, 11), secondParagraph.SourceSpan);
        Assert.Equal("Second para", secondParagraph.Literal);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(5, 7)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Creates_Normalized_SourceSlices_For_SpanBacked_Nodes() {
        const string markdown = "# Title\r\n\r\nParagraph one\r\n";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var heading = result.SyntaxTree.Children[0];
        var paragraph = result.SyntaxTree.Children[1];

        Assert.Equal("# Title\n\nParagraph one\n", result.SourceMarkdown);
        Assert.False(result.PreservesOriginalMarkdown);

        Assert.True(result.TryCreateSourceSlice(heading, out var headingSlice));
        Assert.Equal(MarkdownSourceTextKind.Normalized, headingSlice.TextKind);
        Assert.Equal("# Title", headingSlice.Text);
        Assert.Equal(0, headingSlice.StartOffset);
        Assert.Equal(6, headingSlice.EndOffsetInclusive);

        Assert.True(result.TryCreateSourceSlice(paragraph.SourceSpan!.Value, out var paragraphSlice));
        Assert.Equal("Paragraph one", paragraphSlice.Text);
        Assert.Equal(MarkdownSourceTextKind.Normalized, paragraphSlice.TextKind);
    }

    [Fact]
    public void SourceSlice_LineColumnFallback_Uses_TabExpanded_Columns() {
        const string source = "\tTabbed\n";

        Assert.True(MarkdownSourceSlice.TryCreateFromLineColumns(
            source,
            new MarkdownSourceSpan(1, 1, 1, 4),
            MarkdownSourceTextKind.Normalized,
            out var tabSlice));
        Assert.Equal("\t", tabSlice.Text);
        Assert.Equal(0, tabSlice.StartOffset);
        Assert.Equal(0, tabSlice.EndOffsetInclusive);

        Assert.True(MarkdownSourceSlice.TryCreateFromLineColumns(
            source,
            new MarkdownSourceSpan(1, 5, 1, 10),
            MarkdownSourceTextKind.Normalized,
            out var textSlice));
        Assert.Equal("Tabbed", textSlice.Text);
        Assert.Equal(1, textSlice.StartOffset);
        Assert.Equal(6, textSlice.EndOffsetInclusive);
    }

    [Fact]
    public void SourceColumns_StartOffset_Uses_TabExpanded_Columns() {
        const string source = ":\tTabbed\n";

        var offset = MarkdownSourceColumns.ResolveVisualColumnStartOffset(
            source,
            lineStart: 0,
            lineEndExclusive: 8,
            columnNumber: 5);

        Assert.Equal(2, offset);
        Assert.Equal(":\t", source.Substring(0, offset));
    }

    [Fact]
    public void ParseWithSyntaxTree_PreserveTrivia_Creates_Original_SourceSlices_For_LineEndingEquivalent_Input() {
        const string markdown = "# Title\r\n\r\nParagraph one\r\n";
        var options = new MarkdownLoadOptions {
            PreserveTrivia = true
        };

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);
        var heading = result.SyntaxTree.Children[0];
        var paragraph = result.SyntaxTree.Children[1];

        Assert.True(result.PreservesOriginalMarkdown);
        Assert.Equal(markdown, result.OriginalMarkdown);
        Assert.Equal("# Title\n\nParagraph one\n", result.SourceMarkdown);

        Assert.True(result.TryCreateSourceSlice(heading, out var normalizedSlice));
        Assert.Equal("# Title", normalizedSlice.Text);
        Assert.Equal(MarkdownSourceTextKind.Normalized, normalizedSlice.TextKind);

        Assert.True(result.TryCreateOriginalSourceSlice(heading, out var originalHeadingSlice));
        Assert.Equal(MarkdownSourceTextKind.Original, originalHeadingSlice.TextKind);
        Assert.Equal("# Title", originalHeadingSlice.Text);

        Assert.True(result.TryCreateOriginalSourceSlice(paragraph, out var originalParagraphSlice));
        Assert.Equal(MarkdownSourceTextKind.Original, originalParagraphSlice.TextKind);
        Assert.Equal("Paragraph one", originalParagraphSlice.Text);
        Assert.Equal(markdown.IndexOf("Paragraph one", StringComparison.Ordinal), originalParagraphSlice.StartOffset);
    }

    [Fact]
    public void ParseWithSyntaxTree_PreserveTrivia_Creates_Original_SourceSlices_For_StandaloneCarriageReturns() {
        const string markdown = "# Title\r\rParagraph one\rSecond para";
        var options = new MarkdownLoadOptions {
            PreserveTrivia = true
        };

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);
        var paragraph = result.SyntaxTree.Children[1];

        Assert.True(result.PreservesOriginalMarkdown);
        Assert.Equal(markdown, result.OriginalMarkdown);
        Assert.Equal("# Title\n\nParagraph one\nSecond para", result.SourceMarkdown);

        Assert.True(result.TryCreateOriginalSourceSlice(paragraph, out var originalSlice));
        Assert.Equal(MarkdownSourceTextKind.Original, originalSlice.TextKind);
        Assert.Equal("Paragraph one\rSecond para", originalSlice.Text);
        Assert.Equal(markdown.IndexOf("Paragraph one", StringComparison.Ordinal), originalSlice.StartOffset);
        Assert.Equal(markdown.Length - 1, originalSlice.EndOffsetInclusive);
    }

    [Fact]
    public void ParseWithSyntaxTree_PreserveTrivia_Creates_Original_SourceSlice_When_Text_Is_Equivalent() {
        const string markdown = "# Title\n\nParagraph one\n";
        var options = new MarkdownLoadOptions {
            PreserveTrivia = true
        };

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);
        var paragraph = result.SyntaxTree.Children[1];

        Assert.True(result.PreservesOriginalMarkdown);
        Assert.Equal(markdown, result.OriginalMarkdown);
        Assert.Equal(markdown, result.SourceMarkdown);

        Assert.True(result.TryCreateOriginalSourceSlice(paragraph, out var originalSlice));
        Assert.Equal(MarkdownSourceTextKind.Original, originalSlice.TextKind);
        Assert.Equal("Paragraph one", originalSlice.Text);
    }

    [Fact]
    public void ParseWithSyntaxTree_PreserveTrivia_Rejects_Original_SourceSlice_When_InputNormalization_Changes_Text() {
        const string markdown = "# Ti\u200Btle\n";
        var options = new MarkdownLoadOptions {
            PreserveTrivia = true,
            InputNormalization = new MarkdownInputNormalizationOptions {
                NormalizeZeroWidthSpacingArtifacts = true
            }
        };

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);
        var heading = result.SyntaxTree.Children[0];

        Assert.True(result.PreservesOriginalMarkdown);
        Assert.Equal(markdown, result.OriginalMarkdown);
        Assert.Equal("# Title\n", result.SourceMarkdown);
        Assert.True(result.TryCreateSourceSlice(heading, out var normalizedSlice));
        Assert.Equal("# Title", normalizedSlice.Text);

        Assert.False(result.TryCreateOriginalSourceSlice(heading, out _));
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Returns_FinalDocument_OriginalSyntaxTree_And_TransformDiagnostics() {
        var options = MarkdownLoadOptions.CreateOfficeIMOProfile();
        options.DocumentTransforms.Add(new MarkdownCompactHeadingBoundaryTransform());
        const string markdown = "previous shutdown was unexpected### Reason";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics(markdown, options);

        Assert.Equal(2, result.Document.Blocks.Count);
        Assert.Single(result.SyntaxTree.Children);
        var diagnostic = Assert.Single(result.TransformDiagnostics);
        Assert.Contains(nameof(MarkdownCompactHeadingBoundaryTransform), diagnostic.TransformName, StringComparison.Ordinal);
        Assert.Equal(0, diagnostic.ChangedBlockStartBefore);
        Assert.Equal(1, diagnostic.ChangedBlockCountBefore);
        Assert.Equal(0, diagnostic.ChangedBlockStartAfter);
        Assert.Equal(2, diagnostic.ChangedBlockCountAfter);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 42), diagnostic.AffectedSourceSpan);
        Assert.Equal("Document > Paragraph", diagnostic.AffectedOriginalBlockPath);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 42), diagnostic.AffectedOriginalBlockSpan);
        Assert.Equal("Document > Paragraph > InlineText", diagnostic.AffectedOriginalNodePath);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 42), diagnostic.AffectedOriginalNodeSpan);
        Assert.Equal("Document > Paragraph", diagnostic.AffectedFinalBlockPath);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 42), diagnostic.AffectedFinalBlockSpan);
        Assert.Equal("Document > Paragraph", diagnostic.AffectedFinalNodePath);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 42), diagnostic.AffectedFinalNodeSpan);
        Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(2, result.FinalSyntaxTree.Children.Count);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 42), result.FinalSyntaxTree.Children[0].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 42), result.FinalSyntaxTree.Children[1].SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.Heading, result.FinalSyntaxTree.Children[1].Kind);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Provides_Final_Syntax_Lookup_Helpers() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteFirstParagraphTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("hello", options);

        Assert.Equal("hello", result.FindDeepestNodeAtLine(1)!.Literal);
        Assert.Equal("rewritten", result.FindDeepestFinalNodeAtLine(1)!.Literal);
        Assert.Equal("hello", result.FindDeepestNodeContainingSpan(new MarkdownSourceSpan(1, 1))!.Literal);
        Assert.Equal("rewritten", result.FindDeepestFinalNodeContainingSpan(new MarkdownSourceSpan(1, 1))!.Literal);
        Assert.Equal(new[] { MarkdownSyntaxKind.Document, MarkdownSyntaxKind.Paragraph }, result.FindFinalNodePathAtLine(1).Select(node => node.Kind).ToArray());
        Assert.Equal("rewritten", result.FindNearestFinalBlockOverlappingSpan(new MarkdownSourceSpan(1, 1))!.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Final_AssociatedObject_Lookup_Finds_Nearest_Typed_Object() {
        const string markdown = "Lead [docs](https://example.com) tail";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(result.Document.Blocks));
        var link = Assert.Single(paragraph.Inlines.Nodes.OfType<LinkInline>());

        Assert.Same(link, result.FindFinalAssociatedObjectAtPosition(1, 16));
        Assert.Same(link, result.FindFinalAssociatedObjectAtPosition<LinkInline>(1, 16));
        Assert.Same(paragraph, result.FindFinalAssociatedObjectAtPosition<ParagraphBlock>(1, 16));
        Assert.Same(link, result.FindFinalAssociatedObjectContainingSpan<LinkInline>(new MarkdownSourceSpan(1, 14, 1, 20)));
        Assert.Same(link, result.FindFinalAssociatedObjectOverlappingSpan<LinkInline>(new MarkdownSourceSpan(1, 14, 1, 40)));
        Assert.Null(result.FindFinalAssociatedObjectAtLine<LinkInline>(99));
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Final_AssociatedObject_Lookup_Uses_Final_Tree_After_Document_Rewrite() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteFirstParagraphTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("hello", options);

        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(result.Document.Blocks));

        Assert.Null(result.SyntaxTree.AssociatedObject);
        Assert.Same(paragraph, result.FindFinalAssociatedObjectAtLine<ParagraphBlock>(1));
        Assert.Same(paragraph, result.FindFinalAssociatedObjectContainingSpan<ParagraphBlock>(new MarkdownSourceSpan(1, 1)));
        Assert.Same(paragraph, result.FindFinalAssociatedObjectOverlappingSpan<ParagraphBlock>(new MarkdownSourceSpan(1, 1)));
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Detaches_Original_Syntax_Associations_When_Transform_Replaces_Document() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteFirstParagraphTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("hello", options);

        Assert.Null(result.SyntaxTree.AssociatedObject);
        Assert.Null(Assert.Single(result.SyntaxTree.Children).AssociatedObject);
        Assert.Same(result.Document, result.FinalSyntaxTree.AssociatedObject);
        Assert.IsType<ParagraphBlock>(Assert.Single(result.FinalSyntaxTree.Children).AssociatedObject);
    }

    [Fact]
    public void ParseWithSyntaxTree_Associates_Final_Nested_List_Syntax_To_Live_Semantic_Objects() {
        var markdown = """
- outer
  - inner

    tail
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);

        var semanticOuterList = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        var semanticOuterItem = Assert.IsType<ListItem>(Assert.Single(semanticOuterList.Items));
        var semanticOuterParagraph = Assert.IsType<ParagraphBlock>(semanticOuterItem.ChildBlocks[0]);
        var semanticNestedList = Assert.IsType<UnorderedListBlock>(Assert.Single(semanticOuterItem.NestedBlocks));
        var semanticNestedItem = Assert.IsType<ListItem>(Assert.Single(semanticNestedList.Items));
        var semanticNestedParagraphs = semanticNestedItem.ParagraphBlocks;

        var finalOuterList = Assert.Single(result.FinalSyntaxTree.Children);
        var finalOuterItem = Assert.Single(finalOuterList.Children);
        var finalNestedList = Assert.Single(finalOuterItem.Children, node => node.Kind == MarkdownSyntaxKind.UnorderedList);
        var finalNestedItem = Assert.Single(finalNestedList.Children);
        var finalNestedParagraphs = finalNestedItem.Children.Where(node => node.Kind == MarkdownSyntaxKind.Paragraph).ToArray();

        Assert.Same(semanticOuterList, finalOuterList.AssociatedObject);
        Assert.Same(semanticOuterItem, finalOuterItem.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, finalOuterItem.Children[0].Kind);
        Assert.Same(semanticOuterParagraph, finalOuterItem.Children[1].AssociatedObject);
        Assert.Same(semanticNestedList, finalNestedList.AssociatedObject);
        Assert.Same(semanticNestedItem, finalNestedItem.AssociatedObject);
        Assert.Equal(2, finalNestedParagraphs.Length);
        Assert.Same(semanticNestedParagraphs[0], finalNestedParagraphs[0].AssociatedObject);
        Assert.Same(semanticNestedParagraphs[1], finalNestedParagraphs[1].AssociatedObject);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Transform_SourceSpans_When_Original_Syntax_Has_Reference_Definitions() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteFirstParagraphTransform("rewritten"));
        var markdown = """
[hero]: https://example.com/docs "Docs title"

[hero]
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics(markdown, options);

        var diagnostic = Assert.Single(result.TransformDiagnostics);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 6), diagnostic.AffectedSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 6), Assert.Single(result.FinalSyntaxTree.Children).SourceSpan);
        Assert.Equal("rewritten", Assert.Single(result.FinalSyntaxTree.Children).Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Aggregate_SourceSpans_For_Adjacent_Block_Rewrites() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteFirstTwoParagraphsTransform("first rewritten", "second rewritten"));
        var markdown = """
alpha

beta

gamma
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics(markdown, options);

        var diagnostic = Assert.Single(result.TransformDiagnostics);
        Assert.Equal(0, diagnostic.ChangedBlockStartBefore);
        Assert.Equal(2, diagnostic.ChangedBlockCountBefore);
        Assert.Equal(0, diagnostic.ChangedBlockStartAfter);
        Assert.Equal(2, diagnostic.ChangedBlockCountAfter);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 4), diagnostic.AffectedSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 4), result.FinalSyntaxTree.Children[0].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 4), result.FinalSyntaxTree.Children[1].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(5, 1, 5, 5), result.FinalSyntaxTree.Children[2].SourceSpan);
        Assert.Equal("gamma", result.FinalSyntaxTree.Children[2].Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Aggregate_SourceSpans_For_Adjacent_Block_Merges() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new MergeFirstTwoParagraphsTransform("merged"));
        var markdown = """
alpha

beta

gamma
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics(markdown, options);

        var diagnostic = Assert.Single(result.TransformDiagnostics);
        Assert.Equal(0, diagnostic.ChangedBlockStartBefore);
        Assert.Equal(2, diagnostic.ChangedBlockCountBefore);
        Assert.Equal(0, diagnostic.ChangedBlockStartAfter);
        Assert.Equal(1, diagnostic.ChangedBlockCountAfter);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 4), diagnostic.AffectedSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 4), result.FinalSyntaxTree.Children[0].SourceSpan);
        Assert.Equal("merged", result.FinalSyntaxTree.Children[0].Literal);
        Assert.Equal(new MarkdownSourceSpan(5, 1, 5, 5), result.FinalSyntaxTree.Children[1].SourceSpan);
        Assert.Equal("gamma", result.FinalSyntaxTree.Children[1].Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_SourceProvenance_Across_Chained_Block_Transforms() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteFirstTwoParagraphsTransform("first rewritten", "second rewritten"));
        options.DocumentTransforms.Add(new MergeFirstTwoParagraphsTransform("merged"));
        var markdown = """
alpha

beta

gamma
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics(markdown, options);

        Assert.Equal(2, result.TransformDiagnostics.Count);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 4), result.TransformDiagnostics[0].AffectedSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 4), result.TransformDiagnostics[1].AffectedSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 4), result.FinalSyntaxTree.Children[0].SourceSpan);
        Assert.Equal("merged", result.FinalSyntaxTree.Children[0].Literal);
        Assert.Equal(new MarkdownSourceSpan(5, 1, 5, 5), result.FinalSyntaxTree.Children[1].SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Keeps_InsertOnly_Blocks_Without_SourceProvenance_Across_Later_Rewrites() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new AppendParagraphTransform("tail"));
        options.DocumentTransforms.Add(new RewriteSecondParagraphTransform("tail rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("hello", options);

        Assert.Equal(2, result.TransformDiagnostics.Count);
        Assert.Null(result.TransformDiagnostics[0].AffectedSourceSpan);
        Assert.Null(result.TransformDiagnostics[1].AffectedSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 5), result.FinalSyntaxTree.Children[0].SourceSpan);
        Assert.Null(result.FinalSyntaxTree.Children[1].SourceSpan);
        Assert.Equal("tail rewritten", result.FinalSyntaxTree.Children[1].Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Heading_Structure() {
        var markdown = """
Heading Title
-------------
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var heading = Assert.Single(result.SyntaxTree.Children);
        var headingBlock = Assert.IsType<HeadingBlock>(heading.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.Equal("Heading Title", heading.Literal);

        var level = heading.Children[0];
        Assert.Equal(MarkdownSyntaxKind.HeadingLevel, level.Kind);
        Assert.Equal("2", level.Literal);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 13), level.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 13), headingBlock.LevelSourceSpan);

        var text = heading.Children[1];
        Assert.Equal(MarkdownSyntaxKind.HeadingText, text.Kind);
        Assert.Equal("Heading Title", text.Literal);
        Assert.NotNull(text.SourceSpan);
        Assert.Equal(1, text.SourceSpan!.Value.StartLine);
        Assert.Equal(1, text.SourceSpan!.Value.EndLine);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 13), headingBlock.TextSourceSpan);

        var underlineMarker = Assert.Single(heading.Children, child => child.Kind == MarkdownSyntaxKind.HeadingSetextUnderlineMarker);
        Assert.Equal("-------------", underlineMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 13), underlineMarker.SourceSpan);
        Assert.Null(underlineMarker.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.HeadingLevel, result.FindDeepestNodeAtPosition(2, 4)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Multiline_Setext_Underline_Marker_Token_Syntax() {
        var markdown = """
Foo *bar
baz*
====
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var heading = Assert.Single(result.SyntaxTree.Children);
        var headingBlock = Assert.IsType<HeadingBlock>(heading.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.Equal("Foo *bar baz*", heading.Literal);

        var underlineMarker = Assert.Single(heading.Children, child => child.Kind == MarkdownSyntaxKind.HeadingSetextUnderlineMarker);
        Assert.Equal("====", underlineMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 4), underlineMarker.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 4), headingBlock.LevelSourceSpan);

        var text = Assert.Single(heading.Children, child => child.Kind == MarkdownSyntaxKind.HeadingText);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 2, 4), text.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 2, 4), headingBlock.TextSourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Atx_Heading_Level_And_Text_SourceSpans() {
        const string markdown = "  ###   Trimmed ###";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var heading = Assert.Single(result.SyntaxTree.Children);
        var headingBlock = Assert.IsType<HeadingBlock>(heading.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.Equal("Trimmed", heading.Literal);

        var level = heading.Children[0];
        Assert.Equal(MarkdownSyntaxKind.HeadingLevel, level.Kind);
        Assert.Equal("3", level.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 5), level.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 5), headingBlock.LevelSourceSpan);

        var text = heading.Children[1];
        Assert.Equal(MarkdownSyntaxKind.HeadingText, text.Kind);
        Assert.Equal("Trimmed", text.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 15), text.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 15), headingBlock.TextSourceSpan);
        var openingMarker = Assert.Single(heading.Children, child => child.Kind == MarkdownSyntaxKind.HeadingOpeningMarker);
        Assert.Equal("###", openingMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 5), openingMarker.SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.HeadingLevel, result.FindDeepestNodeAtPosition(1, 4)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(1, 10)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Atx_Heading_Closing_Marker_Token_Syntax() {
        const string markdown = "  ###   Trimmed ###   ";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var heading = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.Equal("Trimmed", heading.Literal);

        Assert.Collection(
            heading.Children,
            level => {
                Assert.Equal(MarkdownSyntaxKind.HeadingLevel, level.Kind);
                Assert.Equal("3", level.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 5), level.SourceSpan);
            },
            text => {
                Assert.Equal(MarkdownSyntaxKind.HeadingText, text.Kind);
                Assert.Equal("Trimmed", text.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 15), text.SourceSpan);
            },
            openingMarker => {
                Assert.Equal(MarkdownSyntaxKind.HeadingOpeningMarker, openingMarker.Kind);
                Assert.Equal("###", openingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 5), openingMarker.SourceSpan);
                Assert.Null(openingMarker.AssociatedObject);
            },
            closingMarker => {
                Assert.Equal(MarkdownSyntaxKind.HeadingClosingMarker, closingMarker.Kind);
                Assert.Equal("###", closingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 17, 1, 19), closingMarker.SourceSpan);
                Assert.Null(closingMarker.AssociatedObject);
            });

        Assert.Equal(MarkdownSyntaxKind.HeadingClosingMarker, result.FindDeepestNodeAtPosition(1, 18)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.Heading, result.FindNearestBlockContainingSpan(heading.Children[3].SourceSpan!.Value)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Preserves_Heading_Inline_Markup_In_Literals() {
        const string markdown = "# **Heading** `Text`";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var heading = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.Equal("**Heading** `Text`", heading.Literal);

        var text = heading.Children[1];
        Assert.Equal(MarkdownSyntaxKind.HeadingText, text.Kind);
        Assert.Equal("**Heading** `Text`", text.Literal);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineStrong,
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineCodeSpan
        }, text.Children.Select(node => node.Kind).ToArray());
        Assert.Equal(3, text.SourceSpan!.Value.StartColumn);
        Assert.Equal(20, text.SourceSpan!.Value.EndColumn);
        Assert.NotNull(text.Children[0].SourceSpan);
        Assert.Equal(3, text.Children[0].SourceSpan!.Value.StartColumn);
        Assert.Equal(13, text.Children[0].SourceSpan!.Value.EndColumn);
        Assert.Collection(text.Children[0].Children,
            openingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, openingMarker.Kind);
                Assert.Equal("**", openingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 4), openingMarker.SourceSpan);
            },
            strongText => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, strongText.Kind);
                Assert.Equal("Heading", strongText.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 11), strongText.SourceSpan);
            },
            closingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, closingMarker.Kind);
                Assert.Equal("**", closingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 12, 1, 13), closingMarker.SourceSpan);
            });
        Assert.NotNull(text.Children[1].SourceSpan);
        Assert.Equal(14, text.Children[1].SourceSpan!.Value.StartColumn);
        Assert.Equal(14, text.Children[1].SourceSpan!.Value.EndColumn);
        Assert.NotNull(text.Children[2].SourceSpan);
        Assert.Equal(15, text.Children[2].SourceSpan!.Value.StartColumn);
        Assert.Equal(20, text.Children[2].SourceSpan!.Value.EndColumn);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Paragraph_Inline_Syntax_Structure() {
        const string markdown = "Use **bold** [docs](https://example.com) and `code`.";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var paragraph = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.Equal("Use **bold** [docs](https://example.com) and `code`.", paragraph.Literal);

        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineStrong,
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineLink,
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineCodeSpan,
            MarkdownSyntaxKind.InlineText
        }, paragraph.Children.Select(node => node.Kind).ToArray());

        var strong = paragraph.Children[1];
        Assert.Equal("bold", strong.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 12), strong.SourceSpan);
        Assert.Collection(strong.Children,
            openingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, openingMarker.Kind);
                Assert.Equal("**", openingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 6), openingMarker.SourceSpan);
                Assert.Null(openingMarker.AssociatedObject);
            },
            strongText => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, strongText.Kind);
                Assert.Equal("bold", strongText.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 7, 1, 10), strongText.SourceSpan);
            },
            closingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, closingMarker.Kind);
                Assert.Equal("**", closingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 11, 1, 12), closingMarker.SourceSpan);
                Assert.Null(closingMarker.AssociatedObject);
            });

        var link = paragraph.Children[3];
        Assert.Equal("https://example.com", link.Literal);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineOpeningMarker,
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineSeparatorMarker,
            MarkdownSyntaxKind.InlineLinkTarget,
            MarkdownSyntaxKind.InlineClosingMarker
        }, link.Children.Select(node => node.Kind).ToArray());
        Assert.Equal("docs", link.Children[1].Literal);
        Assert.Equal("https://example.com", link.Children[3].Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 21, 1, 39), link.Children[3].SourceSpan);

        var code = paragraph.Children[5];
        var codeInline = Assert.IsType<CodeSpanInline>(code.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.InlineCodeSpan, code.Kind);
        Assert.Equal("code", code.Literal);
        Assert.Collection(code.Children,
            openingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, openingMarker.Kind);
                Assert.Equal("`", openingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 46, 1, 46), openingMarker.SourceSpan);
            },
            content => {
                Assert.Equal(MarkdownSyntaxKind.InlineCodeSpanContent, content.Kind);
                Assert.Equal("code", content.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 47, 1, 50), content.SourceSpan);
                Assert.Equal(content.SourceSpan, codeInline.ContentSourceSpan);
            },
            closingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, closingMarker.Kind);
                Assert.Equal("`", closingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 51, 1, 51), closingMarker.SourceSpan);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Code_Span_Marker_And_Content_Tokens() {
        const string markdown = "Use ``code ` tick`` now";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var paragraph = Assert.Single(result.SyntaxTree.Children);
        var code = Assert.Single(paragraph.Children, node => node.Kind == MarkdownSyntaxKind.InlineCodeSpan);
        var codeInline = Assert.IsType<CodeSpanInline>(code.AssociatedObject);

        Assert.Equal("code ` tick", code.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 19), code.SourceSpan);
        Assert.Collection(code.Children,
            openingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, openingMarker.Kind);
                Assert.Equal("``", openingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 6), openingMarker.SourceSpan);
                Assert.Null(openingMarker.AssociatedObject);
            },
            content => {
                Assert.Equal(MarkdownSyntaxKind.InlineCodeSpanContent, content.Kind);
                Assert.Equal("code ` tick", content.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 7, 1, 17), content.SourceSpan);
                Assert.Equal(content.SourceSpan, codeInline.ContentSourceSpan);
                Assert.Null(content.AssociatedObject);
            },
            closingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, closingMarker.Kind);
                Assert.Equal("``", closingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 18, 1, 19), closingMarker.SourceSpan);
                Assert.Null(closingMarker.AssociatedObject);
            });

        Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, result.FindDeepestNodeAtPosition(1, 5)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineCodeSpanContent, result.FindDeepestNodeAtPosition(1, 12)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, result.FindDeepestNodeAtPosition(1, 19)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Escape_And_Decoded_Entity_Tokens() {
        const string markdown = "Use \\*literal\\* and &amp; now";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var paragraph = Assert.Single(result.SyntaxTree.Children);
        var escaped = paragraph.Children
            .Where(node => node.Kind == MarkdownSyntaxKind.InlineText && node.Children.Any(child => child.Kind == MarkdownSyntaxKind.InlineEscapeMarker))
            .ToArray();
        var entity = Assert.Single(
            paragraph.Children,
            node => node.Kind == MarkdownSyntaxKind.InlineText && node.Children.Any(child => child.Kind == MarkdownSyntaxKind.InlineEntitySourceText));

        Assert.Equal(2, escaped.Length);
        Assert.Equal("*", escaped[0].Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 6), escaped[0].SourceSpan);
        var firstEscapedRun = Assert.IsType<MarkdownTextRun>(escaped[0].AssociatedObject);
        Assert.Equal("\\", firstEscapedRun.EscapeMarker);
        Assert.Equal("*", firstEscapedRun.EscapedCharacter);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 5), firstEscapedRun.EscapeMarkerSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 6, 1, 6), firstEscapedRun.EscapedCharacterSourceSpan);
        Assert.Collection(escaped[0].Children,
            escapeMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineEscapeMarker, escapeMarker.Kind);
                Assert.Equal("\\", escapeMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 5), escapeMarker.SourceSpan);
                Assert.Null(escapeMarker.AssociatedObject);
            },
            escapedCharacter => {
                Assert.Equal(MarkdownSyntaxKind.InlineEscapedCharacter, escapedCharacter.Kind);
                Assert.Equal("*", escapedCharacter.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 6, 1, 6), escapedCharacter.SourceSpan);
                Assert.Null(escapedCharacter.AssociatedObject);
            });
        Assert.Collection(escaped[1].Children,
            escapeMarker => Assert.Equal(new MarkdownSourceSpan(1, 14, 1, 14), escapeMarker.SourceSpan),
            escapedCharacter => Assert.Equal(new MarkdownSourceSpan(1, 15, 1, 15), escapedCharacter.SourceSpan));
        var secondEscapedRun = Assert.IsType<MarkdownTextRun>(escaped[1].AssociatedObject);
        Assert.Equal("\\", secondEscapedRun.EscapeMarker);
        Assert.Equal("*", secondEscapedRun.EscapedCharacter);
        Assert.Equal(new MarkdownSourceSpan(1, 14, 1, 14), secondEscapedRun.EscapeMarkerSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 15, 1, 15), secondEscapedRun.EscapedCharacterSourceSpan);

        Assert.Equal("&", entity.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 21, 1, 25), entity.SourceSpan);
        var entityRun = Assert.IsType<DecodedHtmlEntityTextRun>(entity.AssociatedObject);
        Assert.Equal("&amp;", entityRun.SourceText);
        Assert.Equal(new MarkdownSourceSpan(1, 21, 1, 25), entityRun.SourceTextSourceSpan);
        var sourceText = Assert.Single(entity.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineEntitySourceText, sourceText.Kind);
        Assert.Equal("&amp;", sourceText.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 21, 1, 25), sourceText.SourceSpan);
        Assert.Null(sourceText.AssociatedObject);

        Assert.Equal(MarkdownSyntaxKind.InlineEscapeMarker, result.FindDeepestNodeAtPosition(1, 5)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineEscapedCharacter, result.FindDeepestNodeAtPosition(1, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineEntitySourceText, result.FindDeepestNodeAtPosition(1, 21)!.Kind);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineEscapedCharacter
        }, result.FindNodePathAtPosition(1, 6).Select(node => node.Kind).ToArray());
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Hard_Break_Marker_Tokens() {
        const string markdown = "two  \nslash\\\nhtml<br />next";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var hardBreaks = result.SyntaxTree.Descendants()
            .Where(node => node.Kind == MarkdownSyntaxKind.InlineHardBreak)
            .ToArray();

        Assert.Equal(3, hardBreaks.Length);
        Assert.Collection(hardBreaks,
            twoSpaces => {
                Assert.Equal("\\n", twoSpaces.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 5), twoSpaces.SourceSpan);
                var hardBreak = Assert.IsType<HardBreakInline>(twoSpaces.AssociatedObject);
                Assert.Equal("  ", hardBreak.Marker);
                Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 5), hardBreak.MarkerSourceSpan);
                var marker = Assert.Single(twoSpaces.Children);
                Assert.Equal(MarkdownSyntaxKind.InlineHardBreakMarker, marker.Kind);
                Assert.Equal("  ", marker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 5), marker.SourceSpan);
                Assert.Null(marker.AssociatedObject);
            },
            backslash => {
                Assert.Equal("\\n", backslash.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 6, 2, 6), backslash.SourceSpan);
                var hardBreak = Assert.IsType<HardBreakInline>(backslash.AssociatedObject);
                Assert.Equal("\\", hardBreak.Marker);
                Assert.Equal(new MarkdownSourceSpan(2, 6, 2, 6), hardBreak.MarkerSourceSpan);
                var marker = Assert.Single(backslash.Children);
                Assert.Equal(MarkdownSyntaxKind.InlineHardBreakMarker, marker.Kind);
                Assert.Equal("\\", marker.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 6, 2, 6), marker.SourceSpan);
                Assert.Null(marker.AssociatedObject);
            },
            htmlBreak => {
                Assert.Equal("\\n", htmlBreak.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 5, 3, 10), htmlBreak.SourceSpan);
                var hardBreak = Assert.IsType<HardBreakInline>(htmlBreak.AssociatedObject);
                Assert.Equal("<br />", hardBreak.Marker);
                Assert.Equal(new MarkdownSourceSpan(3, 5, 3, 10), hardBreak.MarkerSourceSpan);
                var marker = Assert.Single(htmlBreak.Children);
                Assert.Equal(MarkdownSyntaxKind.InlineHardBreakMarker, marker.Kind);
                Assert.Equal("<br />", marker.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 5, 3, 10), marker.SourceSpan);
                Assert.Null(marker.AssociatedObject);
            });

        Assert.Equal(MarkdownSyntaxKind.InlineHardBreakMarker, result.FindDeepestNodeAtPosition(1, 4)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineHardBreakMarker, result.FindDeepestNodeAtPosition(2, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineHardBreakMarker, result.FindDeepestNodeAtPosition(3, 7)!.Kind);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineHardBreak,
            MarkdownSyntaxKind.InlineHardBreakMarker
        }, result.FindNodePathAtPosition(3, 7).Select(node => node.Kind).ToArray());
    }

    [Fact]
    public void ParseWithSyntaxTree_Maps_Text_After_SoftBreak_GenericAttribute_To_Original_Continuation_Column() {
        const string markdown = "line\n{#soft .wide} tail";
        var options = MarkdownLoadOptions.CreatePortableProfile();
        options.GenericAttributes = true;

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);

        var paragraph = Assert.Single(result.SyntaxTree.Children);
        var text = Assert.Single(paragraph.Children, node => node.Kind == MarkdownSyntaxKind.InlineText);
        Assert.Equal("line tail", text.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 2, 18), text.SourceSpan);
        Assert.Same(text, result.FindDeepestNodeAtPosition(2, 15));
        Assert.DoesNotContain(paragraph.Children, node => node.Kind == MarkdownSyntaxKind.GenericAttributeBlock);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Inline_Link_Metadata_Nodes() {
        const string markdown = "[docs](https://example.com \"Example title\")";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var paragraph = Assert.Single(result.SyntaxTree.Children);
        var link = Assert.Single(paragraph.Children);
        var linkInline = Assert.IsType<LinkInline>(link.AssociatedObject);

        Assert.Equal(MarkdownSyntaxKind.InlineLink, link.Kind);
        Assert.Equal("https://example.com", link.Literal);
        Assert.Collection(link.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 1), node.SourceSpan);
                Assert.Null(node.AssociatedObject);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, node.Kind);
                Assert.Equal("docs", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, node.Kind);
                Assert.Equal("](", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 6, 1, 7), node.SourceSpan);
                Assert.Null(node.AssociatedObject);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, node.Kind);
                Assert.Equal("https://example.com", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 8, 1, 26), node.SourceSpan);
                Assert.Equal(node.SourceSpan, linkInline.UrlSourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTitle, node.Kind);
                Assert.Equal("Example title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 29, 1, 41), node.SourceSpan);
                Assert.Equal(node.SourceSpan, linkInline.TitleSourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal(")", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 43, 1, 43), node.SourceSpan);
                Assert.Null(node.AssociatedObject);
            });

        Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, result.FindDeepestNodeAtPosition(1, 1)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, result.FindDeepestNodeAtPosition(1, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, result.FindDeepestNodeAtPosition(1, 43)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Autolink_Targets_And_Angle_Marker_Metadata() {
        const string markdown = "Go <https://example.com/docs> and mailto:user@example.com";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile());
        var paragraph = Assert.Single(result.SyntaxTree.Children);
        var links = paragraph.Children.Where(node => node.Kind == MarkdownSyntaxKind.InlineLink).ToArray();

        Assert.Equal(2, links.Length);

        var angleTarget = Assert.Single(links[0].Children, node => node.Kind == MarkdownSyntaxKind.InlineLinkTarget);
        var angleLink = Assert.IsType<LinkInline>(links[0].AssociatedObject);
        Assert.Equal("https://example.com/docs", links[0].Literal);
        Assert.Equal("https://example.com/docs", angleTarget.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 28), angleTarget.SourceSpan);
        Assert.Equal(angleTarget.SourceSpan, angleLink.UrlSourceSpan);
        Assert.Collection(links[0].Children,
            openingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, openingMarker.Kind);
                Assert.Equal("<", openingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 4), openingMarker.SourceSpan);
            },
            label => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, label.Kind);
                Assert.Equal("https://example.com/docs", label.Literal);
            },
            target => Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, target.Kind),
            closingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, closingMarker.Kind);
                Assert.Equal(">", closingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 29, 1, 29), closingMarker.SourceSpan);
            });

        var angleMetadata = MarkdownNativeDocument.Parse(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile())
            .EnumerateInlines()
            .First(inline => inline.Kind == MarkdownNativeInlineKind.Link);
        Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 4), Assert.Single(angleMetadata.Metadata, metadata => metadata.Name == "openingMarker").SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 29, 1, 29), Assert.Single(angleMetadata.Metadata, metadata => metadata.Name == "closingMarker").SourceSpan);

        var bareTarget = Assert.Single(links[1].Children, node => node.Kind == MarkdownSyntaxKind.InlineLinkTarget);
        var bareLink = Assert.IsType<LinkInline>(links[1].AssociatedObject);
        Assert.Equal("mailto:user@example.com", bareTarget.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 35, 1, 57), bareTarget.SourceSpan);
        Assert.Equal(bareTarget.SourceSpan, bareLink.UrlSourceSpan);
        Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, result.FindDeepestNodeAtPosition(1, 42)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Bare_Ftp_And_Tel_Autolink_Targets() {
        const string markdown = "See ftp://example.com/file.txt and tel:+123";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile());
        var paragraph = Assert.Single(result.SyntaxTree.Children);
        var links = paragraph.Children.Where(node => node.Kind == MarkdownSyntaxKind.InlineLink).ToArray();

        Assert.Equal(2, links.Length);

        var ftpTarget = Assert.Single(links[0].Children, node => node.Kind == MarkdownSyntaxKind.InlineLinkTarget);
        var telTarget = Assert.Single(links[1].Children, node => node.Kind == MarkdownSyntaxKind.InlineLinkTarget);

        Assert.Equal("ftp://example.com/file.txt", links[0].Literal);
        Assert.Equal("ftp://example.com/file.txt", ftpTarget.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 30), ftpTarget.SourceSpan);
        Assert.Equal("tel:+123", links[1].Literal);
        Assert.Equal("tel:+123", telTarget.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 36, 1, 43), telTarget.SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, result.FindDeepestNodeAtPosition(1, 38)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Footnote_Reference_Label_Metadata_Node() {
        const string markdown = "A [^note]\n\n[^note]: Body";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var paragraph = result.SyntaxTree.Children[0];
        var footnoteRef = Assert.Single(paragraph.Children, node => node.Kind == MarkdownSyntaxKind.InlineFootnoteRef);

        Assert.Equal("note", footnoteRef.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 9), footnoteRef.SourceSpan);
        Assert.Collection(footnoteRef.Children,
            openingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, openingMarker.Kind);
                Assert.Equal("[^", openingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 4), openingMarker.SourceSpan);
                Assert.Null(openingMarker.AssociatedObject);
            },
            labelNode => {
                Assert.Equal(MarkdownSyntaxKind.InlineFootnoteLabel, labelNode.Kind);
                Assert.Equal("note", labelNode.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 8), labelNode.SourceSpan);
            },
            closingMarker => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, closingMarker.Kind);
                Assert.Equal("]", closingMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 9), closingMarker.SourceSpan);
                Assert.Null(closingMarker.AssociatedObject);
            });
        var label = Assert.Single(footnoteRef.Children, node => node.Kind == MarkdownSyntaxKind.InlineFootnoteLabel);
        Assert.Equal(MarkdownSyntaxKind.InlineFootnoteLabel, label.Kind);
        Assert.Equal("note", label.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 8), label.SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, result.FindDeepestNodeAtPosition(1, 3)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineFootnoteLabel, result.FindDeepestNodeAtPosition(1, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, result.FindDeepestNodeAtPosition(1, 9)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Uses_Custom_Inline_Parser_Extensions_With_Nested_Ast_And_SourceSpans() {
        const string markdown = "Lead {{**Bold** core}} tail";
        var options = new MarkdownLoadOptions();
        options.InlineParserExtensions.Add(new MarkdownInlineParserExtension("double-brace", TryParseDoubleBraceInline));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);

        var paragraph = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.Unknown,
            MarkdownSyntaxKind.InlineText
        }, paragraph.Children.Select(node => node.Kind).ToArray());

        var custom = paragraph.Children[1];
        Assert.Equal("double-brace", custom.CustomKind);
        Assert.Equal("{{**Bold** core}}", custom.Literal);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineStrong,
            MarkdownSyntaxKind.InlineText
        }, custom.Children.Select(node => node.Kind).ToArray());

        var customStart = markdown.IndexOf("{{", StringComparison.Ordinal) + 1;
        var customEnd = markdown.IndexOf("}}", StringComparison.Ordinal) + 2;
        Assert.Equal(customStart, custom.SourceSpan!.Value.StartColumn);
        Assert.Equal(customEnd, custom.SourceSpan!.Value.EndColumn);
        Assert.Equal(custom.SourceSpan, ((DoubleBraceInline)custom.AssociatedObject!).SourceSpan);

        var nestedStrong = custom.Children[0];
        Assert.Equal(8, nestedStrong.SourceSpan!.Value.StartColumn);
        Assert.Equal(15, nestedStrong.SourceSpan!.Value.EndColumn);
        Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, result.FindDeepestNodeAtPosition(1, 9)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(1, 18)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Inline_SourceSpans_And_Position_Lookups() {
        const string markdown = "Use **bold** [docs](https://example.com) and `code`.";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var paragraph = Assert.Single(result.SyntaxTree.Children);

        Assert.Equal(1, paragraph.SourceSpan!.Value.StartColumn);
        Assert.Equal(markdown.Length, paragraph.SourceSpan!.Value.EndColumn);

        var strong = paragraph.Children[1];
        Assert.Equal(5, strong.SourceSpan!.Value.StartColumn);
        Assert.Equal(12, strong.SourceSpan!.Value.EndColumn);
        Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, result.FindDeepestNodeAtPosition(1, 5)!.Kind);

        var link = paragraph.Children[3];
        Assert.Equal(14, link.SourceSpan!.Value.StartColumn);
        Assert.Equal(40, link.SourceSpan!.Value.EndColumn);
        Assert.Equal(new MarkdownSourceSpan(1, 21, 1, 39), Assert.Single(link.Children, node => node.Kind == MarkdownSyntaxKind.InlineLinkTarget).SourceSpan);

        var code = paragraph.Children[5];
        Assert.Equal(46, code.SourceSpan!.Value.StartColumn);
        Assert.Equal(51, code.SourceSpan!.Value.EndColumn);

        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(1, 8)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, result.FindDeepestNodeAtPosition(1, 30)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineCodeSpanContent, result.FindDeepestNodeAtPosition(1, 48)!.Kind);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineLink,
            MarkdownSyntaxKind.InlineLinkTarget
        }, result.FindNodePathAtPosition(1, 30).Select(node => node.Kind).ToArray());
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineCodeSpan,
            MarkdownSyntaxKind.InlineCodeSpanContent
        }, result.FindNodePathAtPosition(1, 48).Select(node => node.Kind).ToArray());
        Assert.Equal(MarkdownSyntaxKind.Paragraph, result.FindNearestBlockAtPosition(1, 48)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Associates_SequenceInline_Syntax_To_Wrapper_Objects() {
        const string markdown = "Use **bold**, *emphasis*, ~~strike~~, and ==mark==.";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateOfficeIMOProfile());
        var paragraphBlock = Assert.IsType<ParagraphBlock>(Assert.Single(result.Document.Blocks));
        var paragraphSyntax = Assert.Single(result.FinalSyntaxTree.Children);
        var boldInline = Assert.IsType<BoldSequenceInline>(paragraphBlock.Inlines.Nodes[1]);
        var italicInline = Assert.IsType<ItalicSequenceInline>(paragraphBlock.Inlines.Nodes[3]);
        var strikethroughInline = Assert.IsType<StrikethroughSequenceInline>(paragraphBlock.Inlines.Nodes[5]);
        var highlightInline = Assert.IsType<HighlightSequenceInline>(paragraphBlock.Inlines.Nodes[7]);

        var strongSyntax = paragraphSyntax.Children[1];
        var emphasisSyntax = paragraphSyntax.Children[3];
        var strikethroughSyntax = paragraphSyntax.Children[5];
        var highlightSyntax = paragraphSyntax.Children[7];

        Assert.Same(boldInline, strongSyntax.AssociatedObject);
        Assert.Equal(boldInline.SourceSpan, strongSyntax.SourceSpan);
        Assert.Same(italicInline, emphasisSyntax.AssociatedObject);
        Assert.Equal(italicInline.SourceSpan, emphasisSyntax.SourceSpan);
        Assert.Same(strikethroughInline, strikethroughSyntax.AssociatedObject);
        Assert.Equal(strikethroughInline.SourceSpan, strikethroughSyntax.SourceSpan);
        Assert.Same(highlightInline, highlightSyntax.AssociatedObject);
        Assert.Equal(highlightInline.SourceSpan, highlightSyntax.SourceSpan);
        Assert.IsNotType<InlineSequence>(strongSyntax.AssociatedObject);
        Assert.IsNotType<InlineSequence>(emphasisSyntax.AssociatedObject);
        Assert.IsNotType<InlineSequence>(strikethroughSyntax.AssociatedObject);
        Assert.IsNotType<InlineSequence>(highlightSyntax.AssociatedObject);
    }

    [Fact]
    public void SyntaxBuilder_Associates_BoldItalicSequence_Syntax_To_Wrapper_Object() {
        var boldItalicInline = new BoldItalicSequenceInline(new InlineSequence().Text("both"));
        var paragraph = new ParagraphBlock(new InlineSequence().AddRaw(boldItalicInline));

        var paragraphSyntax = ((ISyntaxMarkdownBlock)paragraph).BuildSyntaxNode(null);
        var strongEmphasisSyntax = Assert.Single(paragraphSyntax.Children);

        Assert.Equal(MarkdownSyntaxKind.InlineStrongEmphasis, strongEmphasisSyntax.Kind);
        Assert.Same(boldItalicInline, strongEmphasisSyntax.AssociatedObject);
        Assert.IsNotType<InlineSequence>(strongEmphasisSyntax.AssociatedObject);
    }

    [Fact]
    public void Table_RowInlines_Reuse_Custom_Inline_Parser_Extensions_When_Table_Clones_Reader_Options() {
        const string markdown = """
| Name |
| --- |
| {{Cell}} |
""";
        var options = new MarkdownLoadOptions();
        options.InlineParserExtensions.Add(new MarkdownInlineParserExtension("double-brace", TryParseDoubleBraceInline));

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options);

        var table = Assert.IsType<TableBlock>(Assert.Single(document.Blocks));
        var cellInlines = Assert.Single(Assert.Single(table.RowInlines));
        var inline = Assert.IsType<DoubleBraceInline>(Assert.Single(cellInlines.Nodes));
        Assert.Equal("Cell", InlinePlainText.Extract(inline.Inlines));
    }

    [Fact]
    public void Custom_Inline_Can_Render_Html_With_Public_Html_Options_Context() {
        const string markdown = "Lead {{core}} tail";
        var options = new MarkdownLoadOptions();
        options.InlineParserExtensions.Add(new MarkdownInlineParserExtension("double-brace", TryParseDoubleBraceInline));

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options);
        var html = document.ToHtml(new MarkdownHtmlExportOptions
        {
            Kind = MarkdownHtmlKind.Fragment,
            Title = "inline-title"
        });

        Assert.Contains("data-inline=\"double-brace\"", html, StringComparison.Ordinal);
        Assert.Contains("data-title=\"inline-title\"", html, StringComparison.Ordinal);
        Assert.Contains(">core<", html, StringComparison.Ordinal);
    }

    [Fact]
    public void Html_Inline_Render_Extension_Overrides_Contextual_Custom_Inline_Rendering() {
        const string markdown = "Lead {{core}} tail";
        var options = new MarkdownLoadOptions();
        options.InlineParserExtensions.Add(new MarkdownInlineParserExtension("double-brace", TryParseDoubleBraceInline));

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options);
        var htmlOptions = new MarkdownHtmlExportOptions
        {
            Kind = MarkdownHtmlKind.Fragment,
            Title = "inline-extension-title"
        };
        htmlOptions.InlineRenderExtensions.Add(new MarkdownInlineHtmlRenderExtension(
            "double-brace-html",
            typeof(DoubleBraceInline),
            static (inline, html) => {
                if (inline is not DoubleBraceInline custom) {
                    return null;
                }

                return "<mark data-inline-extension=\"double-brace\" data-title=\""
                    + System.Net.WebUtility.HtmlEncode(html.Title)
                    + "\">"
                    + System.Net.WebUtility.HtmlEncode(InlinePlainText.Extract(custom.Inlines))
                    + "</mark>";
            }));

        var rendered = document.ToHtml(htmlOptions);

        Assert.Contains("data-inline-extension=\"double-brace\"", rendered, StringComparison.Ordinal);
        Assert.Contains("data-title=\"inline-extension-title\"", rendered, StringComparison.Ordinal);
        Assert.Contains(">core<", rendered, StringComparison.Ordinal);
        Assert.DoesNotContain("data-inline=\"double-brace\"", rendered, StringComparison.Ordinal);
    }

    [Fact]
    public void Html_Inline_Render_Extension_Contextual_Renderer_Can_Read_Body_Context_And_SourceSpan() {
        const string markdown = """
## Intro

Lead {{core}} tail
""";
        var options = new MarkdownLoadOptions();
        options.InlineParserExtensions.Add(new MarkdownInlineParserExtension("double-brace", TryParseDoubleBraceInline));

        var document = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options).Document;
        var htmlOptions = new MarkdownHtmlExportOptions
        {
            Kind = MarkdownHtmlKind.Fragment,
            Title = "inline-context-title"
        };
        htmlOptions.InlineRenderExtensions.Add(MarkdownInlineHtmlRenderExtension.CreateContextual(
            "double-brace-contextual-html",
            typeof(DoubleBraceInline),
            static (inline, context) => {
                if (inline is not DoubleBraceInline custom) {
                    return null;
                }

                var paragraph = custom.Ancestors().OfType<ParagraphBlock>().First();
                var syntax = context.FindSyntaxNode(custom);
                var hasSourceSlice = context.TryCreateSourceSlice(custom, out var sourceSlice);
                return "<mark data-inline-context=\"true\" data-title=\""
                    + System.Net.WebUtility.HtmlEncode(context.Options.Title)
                    + "\" data-block-index=\""
                    + context.GetBlockIndex(paragraph)
                    + "\" data-kind=\""
                    + System.Net.WebUtility.HtmlEncode(syntax?.Kind.ToString() ?? string.Empty)
                    + "\" data-source=\""
                    + System.Net.WebUtility.HtmlEncode(hasSourceSlice ? sourceSlice.Text : string.Empty)
                    + "\">"
                    + System.Net.WebUtility.HtmlEncode(InlinePlainText.Extract(custom.Inlines))
                    + "</mark>";
            }));

        var rendered = document.ToHtml(htmlOptions);

        Assert.Contains("data-inline-context=\"true\"", rendered, StringComparison.Ordinal);
        Assert.Contains("data-title=\"inline-context-title\"", rendered, StringComparison.Ordinal);
        Assert.Contains("data-block-index=\"1\"", rendered, StringComparison.Ordinal);
        Assert.Contains("data-kind=\"Unknown\"", rendered, StringComparison.Ordinal);
        Assert.Contains("data-source=\"{{core}}\"", rendered, StringComparison.Ordinal);
        Assert.Contains(">core<", rendered, StringComparison.Ordinal);
    }

    [Fact]
    public void Html_Inline_Render_Extension_Uses_Last_Matching_Registration() {
        const string markdown = "Lead {{core}} tail";
        var options = new MarkdownLoadOptions();
        options.InlineParserExtensions.Add(new MarkdownInlineParserExtension("double-brace", TryParseDoubleBraceInline));

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options);
        var htmlOptions = new MarkdownHtmlExportOptions
        {
            Kind = MarkdownHtmlKind.Fragment
        };
        htmlOptions.InlineRenderExtensions.Add(new MarkdownInlineHtmlRenderExtension(
            "first-double-brace-html",
            typeof(DoubleBraceInline),
            static (inline, _) => inline is DoubleBraceInline custom
                ? "<span data-inline-extension=\"first\">"
                    + System.Net.WebUtility.HtmlEncode(InlinePlainText.Extract(custom.Inlines))
                    + "</span>"
                : null));
        htmlOptions.InlineRenderExtensions.Add(new MarkdownInlineHtmlRenderExtension(
            "last-double-brace-html",
            typeof(DoubleBraceInline),
            static (inline, _) => inline is DoubleBraceInline custom
                ? "<strong data-inline-extension=\"last\">"
                    + System.Net.WebUtility.HtmlEncode(InlinePlainText.Extract(custom.Inlines))
                    + "</strong>"
                : null));

        var rendered = document.ToHtml(htmlOptions);

        Assert.Contains("data-inline-extension=\"last\"", rendered, StringComparison.Ordinal);
        Assert.Contains("<strong", rendered, StringComparison.Ordinal);
        Assert.Contains(">core<", rendered, StringComparison.Ordinal);
        Assert.DoesNotContain("data-inline-extension=\"first\"", rendered, StringComparison.Ordinal);
    }

    [Fact]
    public void Html_Inline_Render_Extension_Null_Result_Falls_Back_To_Contextual_Rendering() {
        const string markdown = "Lead {{core}} tail";
        var options = new MarkdownLoadOptions();
        options.InlineParserExtensions.Add(new MarkdownInlineParserExtension("double-brace", TryParseDoubleBraceInline));

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options);
        var htmlOptions = new MarkdownHtmlExportOptions
        {
            Kind = MarkdownHtmlKind.Fragment,
            Title = "fallback-title"
        };
        htmlOptions.InlineRenderExtensions.Add(new MarkdownInlineHtmlRenderExtension(
            "noop-double-brace-html",
            typeof(DoubleBraceInline),
            static (_, _) => null));

        var rendered = document.ToHtml(htmlOptions);

        Assert.Contains("data-inline=\"double-brace\"", rendered, StringComparison.Ordinal);
        Assert.Contains("data-title=\"fallback-title\"", rendered, StringComparison.Ordinal);
        Assert.Contains(">core<", rendered, StringComparison.Ordinal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Assigns_Parent_Sibling_And_AssociatedObject_Metadata() {
        const string markdown = "Use **bold** [docs](https://example.com) and `code`.";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Same(result.Document, result.SyntaxTree.AssociatedObject);
        Assert.Null(result.SyntaxTree.Parent);
        Assert.Same(result.SyntaxTree, result.SyntaxTree.Root);

        var paragraph = Assert.Single(result.SyntaxTree.Children);
        Assert.Same(result.SyntaxTree, paragraph.Parent);
        Assert.Equal(0, paragraph.IndexInParent);
        Assert.Null(paragraph.PreviousSibling);
        Assert.Null(paragraph.NextSibling);
        Assert.IsType<ParagraphBlock>(paragraph.AssociatedObject);

        var link = paragraph.Children[3];
        Assert.Same(paragraph, link.Parent);
        Assert.Equal(3, link.IndexInParent);
        Assert.Equal(MarkdownSyntaxKind.InlineText, link.PreviousSibling!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineText, link.NextSibling!.Kind);
        Assert.IsType<LinkInline>(link.AssociatedObject);
        Assert.Equal(new[] { MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.Document }, link.Ancestors().Select(node => node.Kind).ToArray());
        Assert.Equal(new[] { MarkdownSyntaxKind.InlineLink, MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.Document }, link.AncestorsAndSelf().Select(node => node.Kind).ToArray());
        Assert.Same(result.SyntaxTree, link.Root);
    }

    [Fact]
    public void ParseWithSyntaxTree_Assigns_ObjectModel_Parents_Siblings_And_SourceSpans() {
        const string markdown = """
# Title

- first [link](https://example.com)
- second
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var document = result.Document;
        var heading = Assert.IsType<HeadingBlock>(document.Blocks[0]);
        var list = Assert.IsType<UnorderedListBlock>(document.Blocks[1]);
        var firstItem = Assert.IsType<ListItem>(list.Items[0]);
        var secondItem = Assert.IsType<ListItem>(list.Items[1]);
        var headingText = Assert.IsType<MarkdownTextRun>(Assert.Single(heading.Inlines.Nodes));
        var link = Assert.Single(firstItem.Content.Nodes.OfType<LinkInline>());

        Assert.Null(document.Parent);
        Assert.Same(document, heading.Parent);
        Assert.Same(document, list.Parent);
        Assert.Equal(0, heading.IndexInParent);
        Assert.Equal(1, list.IndexInParent);
        Assert.Null(heading.PreviousSibling);
        Assert.Same(list, heading.NextSibling);
        Assert.Same(heading, list.PreviousSibling);

        Assert.Same(heading, heading.Inlines.Parent);
        Assert.Same(heading.Inlines, headingText.Parent);
        Assert.Same(list, firstItem.Parent);
        Assert.Same(list, secondItem.Parent);
        Assert.Equal(0, firstItem.IndexInParent);
        Assert.Equal(1, secondItem.IndexInParent);
        Assert.Same(secondItem, firstItem.NextSibling);
        Assert.Same(firstItem, secondItem.PreviousSibling);
        var firstParagraph = Assert.IsType<ParagraphBlock>(firstItem.ChildBlocks[0]);
        Assert.Same(firstItem, firstParagraph.Parent);
        Assert.Same(firstParagraph, firstItem.Content.Parent);
        Assert.Same(firstItem.Content, link.Parent);

        Assert.Same(document, link.Document);
        Assert.Same(document, link.Root);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 4, 8), document.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 7), heading.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 7), heading.Inlines.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 7), headingText.SourceSpan);
    }

    [Fact]
    public void FluentDocument_Assigns_ObjectModel_Parents_Without_SyntaxTree() {
        var document = MarkdownDocument.Create()
            .H1("Title")
            .BulletList(list => {
                list.Item("first");
                list.Item("second");
            });

        var heading = Assert.IsType<HeadingBlock>(document.Blocks[0]);
        var list = Assert.IsType<UnorderedListBlock>(document.Blocks[1]);
        var firstItem = Assert.IsType<ListItem>(list.Items[0]);
        var secondItem = Assert.IsType<ListItem>(list.Items[1]);
        var firstText = Assert.IsType<MarkdownTextRun>(Assert.Single(firstItem.Content.Nodes));

        Assert.Same(document, heading.Parent);
        Assert.Same(document, list.Parent);
        Assert.Same(heading, heading.Inlines.Parent);
        Assert.Same(list, firstItem.Parent);
        Assert.Same(list, secondItem.Parent);
        var firstParagraph = Assert.IsType<ParagraphBlock>(firstItem.ChildBlocks[0]);
        Assert.Same(firstItem, firstParagraph.Parent);
        Assert.Same(firstParagraph, firstItem.Content.Parent);
        Assert.Same(firstItem.Content, firstText.Parent);
        Assert.Null(heading.SourceSpan);
        Assert.Equal(new MarkdownObject[] { heading, list }, document.ChildObjects.ToArray());
        Assert.Equal(new MarkdownObject[] { firstItem, secondItem }, list.ChildObjects.ToArray());
        Assert.Equal(new MarkdownObject[] { firstItem, list, document }, firstItem.AncestorsAndSelf().ToArray());
    }

    [Fact]
    public void ListItem_ParagraphBlocks_And_TableCells_Are_Stable_Owned_Nodes() {
        const string markdown = """
- first paragraph

  second paragraph

| Name | Value |
| --- | --- |
| One | 1 |
""";

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);
        var list = Assert.IsType<UnorderedListBlock>(document.Blocks[0]);
        var item = Assert.Single(list.Items);
        var table = Assert.IsType<TableBlock>(document.Blocks[1]);

        var firstParagraphRead1 = item.ParagraphBlocks[0];
        var firstParagraphRead2 = item.ParagraphBlocks[0];
        var secondParagraph = item.ParagraphBlocks[1];
        var blockChildrenRead1 = item.ChildBlocks;
        var blockChildrenRead2 = item.ChildBlocks;

        Assert.Same(firstParagraphRead1, firstParagraphRead2);
        Assert.Same(blockChildrenRead1[0], blockChildrenRead2[0]);
        Assert.Same(item, firstParagraphRead1.Parent);
        Assert.Same(item, secondParagraph.Parent);
        Assert.Same(firstParagraphRead1, item.Content.Parent);
        Assert.Same(secondParagraph, item.AdditionalParagraphs[0].Parent);

        var headerRead1 = table.HeaderCells[0];
        var headerRead2 = table.HeaderCells[0];
        var bodyRead1 = table.RowCells[0][1];
        var bodyRead2 = table.GetCell(0, 1);
        var headerRow = table.HeaderRow;
        var bodyRow = table.BodyRows[0];

        Assert.Same(headerRead1, headerRead2);
        Assert.Same(bodyRead1, bodyRead2);
        Assert.NotNull(headerRow);
        Assert.Same(table, headerRow!.Parent);
        Assert.Same(table, bodyRow.Parent);
        Assert.Same(headerRow, headerRead1.Parent);
        Assert.Same(bodyRow, bodyRead1.Parent);
        Assert.All(headerRow.Cells, cell => Assert.Same(headerRow, cell.Parent));
        Assert.All(bodyRow.Cells, cell => Assert.Same(bodyRow, cell.Parent));
        Assert.Equal(new[] { headerRead1, table.HeaderCells[1], table.RowCells[0][0], bodyRead1 }, table.EnumerateCells().ToArray());
    }

    [Fact]
    public void ListItem_Public_ChildBlocks_And_ChildContainer_Interface_Use_Canonical_ChildBlocks_Projection() {
        const string markdown = """
- lead

  second

  > quoted
""";

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);
        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(document.Blocks));
        var item = Assert.Single(list.Items);
        var blockChildren = item.ChildBlocks;

        Assert.Collection(
            blockChildren,
            block => Assert.Equal("lead", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
            block => Assert.Equal("second", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
            block => Assert.Equal("quoted", Assert.IsType<ParagraphBlock>(Assert.Single(Assert.IsType<QuoteBlock>(block).ChildBlocks)).Inlines.RenderMarkdown()));
        Assert.Equal(blockChildren, item.ChildBlocks);
        Assert.Equal(blockChildren, ((IChildMarkdownBlockContainer)item).ChildBlocks);
        Assert.Collection(item.NestedBlocks, block => Assert.IsType<QuoteBlock>(block));
    }

    [Fact]
    public void ListItem_SyntaxChild_Owner_Interface_Uses_Parsed_ChildBlocks() {
        const string markdown = """
- lead

  second

  > quoted
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        var item = Assert.Single(list.Items);

        var providedChildren = ((ISyntaxChildrenMarkdownBlock)item).ProvidedSyntaxChildren;
        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)item).BuildOwnedSyntaxChildren();
        var finalItem = Assert.Single(Assert.Single(result.FinalSyntaxTree.Children).Children);

        Assert.NotNull(providedChildren);
        Assert.Equal(
            new[] { MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.Quote },
            providedChildren!.Select(child => child.Kind).ToArray());
        Assert.Equal(providedChildren.Count, ownedChildren.Count);
        Assert.Same(item.ParagraphBlocks[0], ownedChildren[0].AssociatedObject);
        Assert.Same(item.ParagraphBlocks[1], ownedChildren[1].AssociatedObject);
        Assert.Same(item.NestedBlocks[0], ownedChildren[2].AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, finalItem.Children[0].Kind);
        Assert.Equal(ownedChildren.Select(child => child.Kind), finalItem.Children.Skip(1).Select(child => child.Kind));
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
    }

    [Fact]
    public void ListItem_SyntaxChild_Owner_Interface_Drops_Stale_Cached_Children_After_Public_Projection_Changes() {
        const string markdown = """
- lead

  second

  > quoted
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        var item = Assert.Single(list.Items);
        var quote = Assert.IsType<QuoteBlock>(Assert.Single(item.NestedBlocks));
        var originalQuoteSyntax = Assert.Single(item.SyntaxChildren, child => child.Kind == MarkdownSyntaxKind.Quote);

        item.AdditionalParagraphs.Clear();

        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)item).BuildOwnedSyntaxChildren();

        Assert.Equal(new[] { MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.Quote }, ownedChildren.Select(child => child.Kind).ToArray());
        Assert.Same(item.ParagraphBlocks[0], ownedChildren[0].AssociatedObject);
        Assert.Same(quote, ownedChildren[1].AssociatedObject);
        Assert.Equal(originalQuoteSyntax.SourceSpan, ownedChildren[1].SourceSpan);
        Assert.DoesNotContain(ownedChildren, child => child.Kind == MarkdownSyntaxKind.Paragraph && child.Literal == "second");
    }

    [Fact]
    public void ParseWithSyntaxTree_Associates_ListItem_Paragraph_Syntax_To_ParagraphBlocks() {
        const string markdown = """
- first paragraph

  second paragraph
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        var item = Assert.Single(list.Items);
        var listSyntax = Assert.Single(result.FinalSyntaxTree.Children);
        var itemSyntax = Assert.Single(listSyntax.Children);

        Assert.Equal(2, item.ParagraphBlocks.Count);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.ListMarker,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.Paragraph
        }, itemSyntax.Children.Select(child => child.Kind).ToArray());
        Assert.Equal("-", itemSyntax.Children[0].Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 1), itemSyntax.Children[0].SourceSpan);
        Assert.Same(item.ParagraphBlocks[0], itemSyntax.Children[1].AssociatedObject);
        Assert.Same(item.ParagraphBlocks[1], itemSyntax.Children[2].AssociatedObject);
        Assert.Equal(item.ParagraphBlocks[0].SourceSpan, itemSyntax.Children[1].SourceSpan);
        Assert.Equal(item.ParagraphBlocks[1].SourceSpan, itemSyntax.Children[2].SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_ListItem_Marker_Token_Syntax() {
        var markdown = """
- [X] Done

10) Ordered
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile());
        var unorderedItem = Assert.Single(result.SyntaxTree.Children[0].Children);
        var orderedItem = Assert.Single(result.SyntaxTree.Children[1].Children);

        Assert.Collection(
            unorderedItem.Children.Take(3),
            marker => {
                Assert.Equal(MarkdownSyntaxKind.ListMarker, marker.Kind);
                Assert.Equal("-", marker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 1), marker.SourceSpan);
                Assert.Null(marker.AssociatedObject);
            },
            taskMarker => {
                Assert.Equal(MarkdownSyntaxKind.TaskListMarker, taskMarker.Kind);
                Assert.Equal("[X]", taskMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 5), taskMarker.SourceSpan);
                Assert.Null(taskMarker.AssociatedObject);
            },
            paragraph => Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind));

        var orderedMarker = orderedItem.Children[0];
        Assert.Equal(MarkdownSyntaxKind.ListMarker, orderedMarker.Kind);
        Assert.Equal("10)", orderedMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), orderedMarker.SourceSpan);

        Assert.Equal(MarkdownSyntaxKind.ListMarker, result.FindDeepestNodeAtPosition(1, 1)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.TaskListMarker, result.FindDeepestNodeAtPosition(1, 4)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, result.FindDeepestNodeAtPosition(3, 2)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtLine(1)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_ThematicBreak_Marker_Token_Syntax() {
        const string markdown = "  * * *  \n\n---";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());
        Assert.Equal(2, result.SyntaxTree.Children.Count);

        var spacedRule = result.SyntaxTree.Children[0];
        Assert.Equal(MarkdownSyntaxKind.HorizontalRule, spacedRule.Kind);
        Assert.Equal("---", spacedRule.Literal);
        var spacedMarker = Assert.Single(spacedRule.Children);
        Assert.Equal(MarkdownSyntaxKind.ThematicBreakMarker, spacedMarker.Kind);
        Assert.Equal("* * *", spacedMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 7), spacedMarker.SourceSpan);
        Assert.Null(spacedMarker.AssociatedObject);

        var dashRule = result.SyntaxTree.Children[1];
        var dashMarker = Assert.Single(dashRule.Children);
        Assert.Equal(MarkdownSyntaxKind.ThematicBreakMarker, dashMarker.Kind);
        Assert.Equal("---", dashMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), dashMarker.SourceSpan);

        Assert.Equal(MarkdownSyntaxKind.ThematicBreakMarker, result.FindDeepestNodeAtPosition(1, 5)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.HorizontalRule, result.FindNearestBlockContainingSpan(spacedMarker.SourceSpan!.Value)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Quote_Marker_Token_Syntax() {
        var markdown = """
> alpha
> beta
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());
        var quote = Assert.Single(result.SyntaxTree.Children);

        Assert.Equal(MarkdownSyntaxKind.Quote, quote.Kind);
        Assert.Collection(
            quote.Children.Take(3),
            firstMarker => {
                Assert.Equal(MarkdownSyntaxKind.QuoteMarker, firstMarker.Kind);
                Assert.Equal(">", firstMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 1), firstMarker.SourceSpan);
                Assert.Null(firstMarker.AssociatedObject);
            },
            secondMarker => {
                Assert.Equal(MarkdownSyntaxKind.QuoteMarker, secondMarker.Kind);
                Assert.Equal(">", secondMarker.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 1), secondMarker.SourceSpan);
                Assert.Null(secondMarker.AssociatedObject);
            },
            paragraph => Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind));

        Assert.Equal(MarkdownSyntaxKind.QuoteMarker, result.FindDeepestNodeAtPosition(1, 1)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtLine(1)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.Quote, result.FindNearestBlockContainingSpan(quote.Children[0].SourceSpan!.Value)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Keeps_BlankLine_Separated_Nested_Quote_And_NonOne_Ordered_List_As_Separate_ListItem_Blocks() {
        const string markdown = """
- outer
  > alpha

  10. beta
      gamma
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        var item = Assert.Single(list.Items);
        var quote = Assert.IsType<QuoteBlock>(item.NestedBlocks[0]);
        var ordered = Assert.IsType<OrderedListBlock>(item.NestedBlocks[1]);
        var nestedItem = Assert.Single(ordered.Items);
        var listSyntax = Assert.Single(result.FinalSyntaxTree.Children);
        var itemSyntax = Assert.Single(listSyntax.Children);

        Assert.Equal("outer", item.Content.RenderMarkdown());
        Assert.Same(item.ParagraphBlocks[0], item.ChildBlocks[0]);
        Assert.Same(quote, item.ChildBlocks[1]);
        Assert.Same(ordered, item.ChildBlocks[2]);
        Assert.Equal("alpha", Assert.IsType<ParagraphBlock>(Assert.Single(quote.ChildBlocks)).Inlines.RenderMarkdown());
        Assert.Equal(10, ordered.Start);
        Assert.Equal("beta gamma", nestedItem.Content.RenderMarkdown());
        Assert.Equal(new[] {
            MarkdownSyntaxKind.ListMarker,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.Quote,
            MarkdownSyntaxKind.OrderedList
        }, itemSyntax.Children.Select(child => child.Kind).ToArray());
        Assert.Same(item.ParagraphBlocks[0], itemSyntax.Children[1].AssociatedObject);
        Assert.Same(quote, itemSyntax.Children[2].AssociatedObject);
        Assert.Same(ordered, itemSyntax.Children[3].AssociatedObject);
    }

    [Fact]
    public void ParseWithSyntaxTree_Keeps_Nested_Quote_And_NonOne_Ordered_List_As_Separate_ListItem_Blocks() {
        const string markdown = """
- outer
  > alpha
  10. beta
      gamma
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        var item = Assert.Single(list.Items);
        var quote = Assert.IsType<QuoteBlock>(item.NestedBlocks[0]);
        var ordered = Assert.IsType<OrderedListBlock>(item.NestedBlocks[1]);
        var nestedItem = Assert.Single(ordered.Items);
        var listSyntax = Assert.Single(result.FinalSyntaxTree.Children);
        var itemSyntax = Assert.Single(listSyntax.Children);

        Assert.Equal("outer", item.Content.RenderMarkdown());
        Assert.Same(item.ParagraphBlocks[0], item.ChildBlocks[0]);
        Assert.Same(quote, item.ChildBlocks[1]);
        Assert.Same(ordered, item.ChildBlocks[2]);
        Assert.Equal("alpha", Assert.IsType<ParagraphBlock>(Assert.Single(quote.ChildBlocks)).Inlines.RenderMarkdown());
        Assert.Equal(10, ordered.Start);
        Assert.Equal("beta gamma", nestedItem.Content.RenderMarkdown());
        Assert.Equal(new[] {
            MarkdownSyntaxKind.ListMarker,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.Quote,
            MarkdownSyntaxKind.OrderedList
        }, itemSyntax.Children.Select(child => child.Kind).ToArray());
        Assert.Same(item.ParagraphBlocks[0], itemSyntax.Children[1].AssociatedObject);
        Assert.Same(quote, itemSyntax.Children[2].AssociatedObject);
        Assert.Same(ordered, itemSyntax.Children[3].AssociatedObject);
        Assert.Equal(new MarkdownSourceSpan(2, 3, 2, 9), quote.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 4, 11), ordered.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 5), nestedItem.MarkerSourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Assigns_SourceSpans_To_TableCell_Ast_Objects() {
        const string markdown = """
| Name | Value |
| --- | --- |
| One | 1 |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(result.Document.Blocks));

        var header = table.GetHeaderCell(0);
        var body = table.GetCell(0, 1);

        Assert.NotNull(header);
        Assert.NotNull(body);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 11), table.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 6), header!.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 9), body!.SourceSpan);
    }

    [Fact]
    public void MarkdownVisitor_Walks_Public_ObjectTree_In_DepthFirst_Order() {
        var document = OfficeIMO.Markdown.MarkdownDocument.Parse("""
# Title

- first

| Name | Value |
| --- | --- |
| One | 1 |
""");

        var visitor = new CollectingMarkdownVisitor();
        document.Accept(visitor);

        Assert.Equal(new[] {
            "MarkdownDocument",
            "HeadingBlock",
            "InlineSequence",
            "MarkdownTextRun",
            "UnorderedListBlock",
            "ListItem",
            "ParagraphBlock",
            "InlineSequence",
            "MarkdownTextRun",
            "TableBlock",
            "TableRow",
            "TableCell",
            "ParagraphBlock",
            "InlineSequence",
            "MarkdownTextRun",
            "TableCell",
            "ParagraphBlock",
            "InlineSequence",
            "MarkdownTextRun",
            "TableRow",
            "TableCell",
            "ParagraphBlock",
            "InlineSequence",
            "MarkdownTextRun",
            "TableCell",
            "ParagraphBlock",
            "InlineSequence",
            "MarkdownTextRun"
        }, visitor.NodeKinds);
    }

    [Fact]
    public void MarkdownRewriter_Rewrites_Nested_Block_Content_And_Rebinds_Parents() {
        var document = OfficeIMO.Markdown.MarkdownDocument.Parse("""
> before

- item
""");

        document.Rewrite(new ReplaceParagraphRewriter("after"));

        var quote = Assert.IsType<QuoteBlock>(document.Blocks[0]);
        var quoteParagraph = Assert.IsType<ParagraphBlock>(Assert.Single(quote.ChildBlocks));
        Assert.Equal("after", quoteParagraph.Inlines.RenderMarkdown());
        Assert.Same(quote, quoteParagraph.Parent);
        Assert.Same(quoteParagraph, quoteParagraph.Inlines.Parent);

        var list = Assert.IsType<UnorderedListBlock>(document.Blocks[1]);
        var itemParagraph = Assert.IsType<ParagraphBlock>(Assert.Single(list.Items[0].ChildBlocks));
        Assert.Equal("after", itemParagraph.Inlines.RenderMarkdown());
        Assert.Same(list.Items[0], itemParagraph.Parent);
        Assert.Same(itemParagraph, itemParagraph.Inlines.Parent);
    }

    [Fact]
    public void MarkdownRewriter_Keeps_ListItem_BlockProjection_Canonical_After_Rewriting_Loose_Items() {
        var document = OfficeIMO.Markdown.MarkdownDocument.Parse("""
- lead

  second

  > quoted
""");

        document.Rewrite(new ReplaceParagraphRewriter("after"));

        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(document.Blocks));
        var item = Assert.Single(list.Items);
        var blocks = item.ChildBlocks.ToArray();

        Assert.Equal("after", item.Content.RenderMarkdown());
        Assert.Equal("after", Assert.Single(item.AdditionalParagraphs).RenderMarkdown());
        Assert.Collection(
            blocks,
            block => Assert.Equal("after", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
            block => Assert.Equal("after", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
            block => {
                var quote = Assert.IsType<QuoteBlock>(block);
                Assert.Equal("after", Assert.IsType<ParagraphBlock>(Assert.Single(quote.ChildBlocks)).Inlines.RenderMarkdown());
            });

        Assert.Same(item, Assert.IsAssignableFrom<MarkdownObject>(blocks[0]).Parent);
        Assert.Same(item, Assert.IsAssignableFrom<MarkdownObject>(blocks[1]).Parent);
        Assert.Same(item, Assert.IsAssignableFrom<MarkdownObject>(blocks[2]).Parent);
    }

    [Fact]
    public void MarkdownRewriter_Preserves_ListItem_SyntaxChildren_When_BlockProjection_Is_Unchanged() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
- lead

  second

  > quoted
""");
        var document = result.Document;
        var list = Assert.IsType<UnorderedListBlock>(Assert.Single(document.Blocks));
        var item = Assert.Single(list.Items);
        var syntaxChildren = item.SyntaxChildren.ToArray();

        Assert.Equal(new[] {
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.Quote
        }, syntaxChildren.Select(child => child.Kind).ToArray());

        document.Rewrite(new IdentityMarkdownRewriter());

        Assert.Equal(syntaxChildren.Length, item.SyntaxChildren.Count);
        for (int i = 0; i < syntaxChildren.Length; i++) {
            Assert.Same(syntaxChildren[i], item.SyntaxChildren[i]);
        }

        var finalTree = OfficeIMO.Markdown.MarkdownReader.BuildFinalSyntaxTree(document, result.SyntaxTree);
        var finalList = Assert.Single(finalTree.Children);
        var finalItem = Assert.Single(finalList.Children);

        Assert.Equal(new[] {
            MarkdownSyntaxKind.ListMarker,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.Quote
        }, finalItem.Children.Select(child => child.Kind).ToArray());
        Assert.Same(item.ParagraphBlocks[0], finalItem.Children[1].AssociatedObject);
        Assert.Same(item.ParagraphBlocks[1], finalItem.Children[2].AssociatedObject);
        Assert.Same(item.NestedBlocks[0], finalItem.Children[3].AssociatedObject);
    }

    [Fact]
    public void MarkdownSourceSpan_Uses_ColumnAware_Equality_Containment_And_Overlap() {
        var outer = new MarkdownSourceSpan(3, 5, 3, 20);
        var inner = new MarkdownSourceSpan(3, 8, 3, 12);
        var disjointSameLine = new MarkdownSourceSpan(3, 21, 3, 24);
        var sameLinesDifferentColumns = new MarkdownSourceSpan(3, 1, 3, 4);

        Assert.NotEqual(outer, sameLinesDifferentColumns);
        Assert.True(outer.Contains(inner));
        Assert.False(outer.Contains(disjointSameLine));
        Assert.False(outer.Overlaps(disjointSameLine));
        Assert.True(outer.Overlaps(new MarkdownSourceSpan(3, 20, 3, 24)));
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Paragraph_Image_And_HardBreak_Inline_Nodes() {
        const string markdown = "See ![Alt](image.png \"Title\")  \nnext";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var paragraph = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineImage,
            MarkdownSyntaxKind.InlineHardBreak,
            MarkdownSyntaxKind.InlineText
        }, paragraph.Children.Select(node => node.Kind).ToArray());

        var image = paragraph.Children[1];
        var imageInline = Assert.IsType<ImageInline>(image.AssociatedObject);
        Assert.Equal("image.png", image.Literal);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineOpeningMarker,
            MarkdownSyntaxKind.ImageAlt,
            MarkdownSyntaxKind.InlineSeparatorMarker,
            MarkdownSyntaxKind.ImageSource,
            MarkdownSyntaxKind.ImageTitle,
            MarkdownSyntaxKind.InlineClosingMarker
        }, image.Children.Select(node => node.Kind).ToArray());
        Assert.Equal("![", image.Children[0].Literal);
        Assert.Equal("Alt", image.Children[1].Literal);
        Assert.Equal("](", image.Children[2].Literal);
        Assert.Equal("image.png", image.Children[3].Literal);
        Assert.Equal("Title", image.Children[4].Literal);
        Assert.Equal(")", image.Children[5].Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 6), image.Children[0].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 7, 1, 9), image.Children[1].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 10, 1, 11), image.Children[2].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 12, 1, 20), image.Children[3].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 23, 1, 27), image.Children[4].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 29, 1, 29), image.Children[5].SourceSpan);
        Assert.Equal(image.Children[1].SourceSpan, imageInline.AltSourceSpan);
        Assert.Equal(image.Children[3].SourceSpan, imageInline.SrcSourceSpan);
        Assert.Equal(image.Children[4].SourceSpan, imageInline.TitleSourceSpan);
        Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, result.FindDeepestNodeAtPosition(1, 5)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, result.FindDeepestNodeAtPosition(1, 10)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ImageSource, result.FindDeepestNodeAtPosition(1, 15)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ImageTitle, result.FindDeepestNodeAtPosition(1, 24)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, result.FindDeepestNodeAtPosition(1, 29)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Inline_Image_Link_Metadata_Nodes_And_Spans() {
        const string markdown = "See [![Alt text](https://example.com/image.png \"Image title\")](https://example.com/docs \"Link title\")";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var paragraph = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineImageLink
        }, paragraph.Children.Select(node => node.Kind).ToArray());

        var imageLink = paragraph.Children[1];
        var imageLinkInline = Assert.IsType<ImageLinkInline>(imageLink.AssociatedObject);
        Assert.Equal("https://example.com/docs", imageLink.Literal);
        Assert.Collection(imageLink.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 5), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageAlt, node.Kind);
                Assert.Equal("Alt text", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 8, 1, 15), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageSource, node.Kind);
                Assert.Equal("https://example.com/image.png", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 18, 1, 46), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageTitle, node.Kind);
                Assert.Equal("Image title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 49, 1, 59), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, node.Kind);
                Assert.Equal("](", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 62, 1, 63), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkTarget, node.Kind);
                Assert.Equal("https://example.com/docs", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 64, 1, 87), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkTitle, node.Kind);
                Assert.Equal("Link title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 90, 1, 99), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal(")", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 101, 1, 101), node.SourceSpan);
            });

        Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, result.FindDeepestNodeAtPosition(1, 5)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ImageSource, result.FindDeepestNodeAtPosition(1, 25)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ImageTitle, result.FindDeepestNodeAtPosition(1, 52)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, result.FindDeepestNodeAtPosition(1, 62)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ImageLinkTitle, result.FindDeepestNodeAtPosition(1, 92)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, result.FindDeepestNodeAtPosition(1, 101)!.Kind);
        Assert.Equal(imageLink.Children[1].SourceSpan, imageLinkInline.AltSourceSpan);
        Assert.Equal(imageLink.Children[2].SourceSpan, imageLinkInline.ImageUrlSourceSpan);
        Assert.Equal(imageLink.Children[3].SourceSpan, imageLinkInline.TitleSourceSpan);
        Assert.Equal(imageLink.Children[5].SourceSpan, imageLinkInline.LinkUrlSourceSpan);
        Assert.Equal(imageLink.Children[6].SourceSpan, imageLinkInline.LinkTitleSourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Preserves_Raw_Image_Alt_Syntax_While_Rendering_Plain_Alt_Text() {
        const string markdown = "Lead ![foo *bar*](train.jpg \"train & tracks\")";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());
        var paragraph = Assert.Single(result.SyntaxTree.Children);
        var image = Assert.Single(paragraph.Children, node => node.Kind == MarkdownSyntaxKind.InlineImage);

        Assert.Collection(image.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("![", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 6, 1, 7), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageAlt, node.Kind);
                Assert.Equal("foo *bar*", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 8, 1, 16), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, node.Kind);
                Assert.Equal("](", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 17, 1, 18), node.SourceSpan);
            },
            node => Assert.Equal(MarkdownSyntaxKind.ImageSource, node.Kind),
            node => Assert.Equal(MarkdownSyntaxKind.ImageTitle, node.Kind),
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal(")", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 45, 1, 45), node.SourceSpan);
            });

        var html = result.Document.ToHtml(new MarkdownHtmlExportOptions
        {
            Style = MarkdownHtmlStyle.Plain,
            CssDelivery = MarkdownCssDelivery.None,
            BodyClass = null,

            Kind = global::OfficeIMO.Markdown.MarkdownHtmlKind.Fragment
        });

        Assert.Equal("<p>Lead <img src=\"train.jpg\" alt=\"foo bar\" title=\"train &amp; tracks\" /></p>", html);
    }

    [Fact]
    public void ParseWithSyntaxTree_CommonMark_Profile_Leaves_Standalone_Image_Lines_Inside_Paragraphs() {
        const string markdown = "![foo *bar*](train.jpg \"train & tracks\")\n";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        var paragraph = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);

        var image = Assert.Single(paragraph.Children, node => node.Kind == MarkdownSyntaxKind.InlineImage);
        Assert.Equal("train.jpg", image.Literal);
        Assert.Collection(image.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("![", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageAlt, node.Kind);
                Assert.Equal("foo *bar*", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, node.Kind);
                Assert.Equal("](", node.Literal);
            },
            node => Assert.Equal(MarkdownSyntaxKind.ImageSource, node.Kind),
            node => Assert.Equal(MarkdownSyntaxKind.ImageTitle, node.Kind),
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal(")", node.Literal);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_CommonMark_Profile_Uses_Full_PostMarker_Padding_For_List_Continuation_Spans() {
        const string markdown = """
 -    one

      two
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        var list = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);

        var item = Assert.Single(list.Children);
        Assert.Equal(MarkdownSyntaxKind.ListItem, item.Kind);
        Assert.Equal(3, item.Children.Count);

        Assert.Equal(MarkdownSyntaxKind.ListMarker, item.Children[0].Kind);
        Assert.Equal("-", item.Children[0].Literal);

        var lead = item.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, lead.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 7, 1, 9), lead.SourceSpan);
        Assert.Equal("one", lead.Literal);

        var trailing = item.Children[2];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, trailing.Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 9), trailing.SourceSpan);
        Assert.Equal("two", trailing.Literal);

        var deepest = result.FindDeepestNodeAtPosition(3, 8);
        Assert.NotNull(deepest);
        Assert.Equal(MarkdownSyntaxKind.InlineText, deepest!.Kind);
        Assert.Equal("two", deepest.Literal);

        var nearestBlock = result.FindNearestBlockAtPosition(3, 8);
        Assert.NotNull(nearestBlock);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, nearestBlock!.Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 9), nearestBlock.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_CommonMark_Profile_Represents_CodeFirst_List_Items_As_Block_Children() {
        const string markdown = """
1.     indented code
   paragraph

       more code
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        var list = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.OrderedList, list.Kind);

        var item = Assert.Single(list.Children);
        Assert.Equal(MarkdownSyntaxKind.ListItem, item.Kind);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.ListMarker,
            MarkdownSyntaxKind.CodeBlock,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.CodeBlock
        }, item.Children.Select(node => node.Kind).ToArray());

        var firstCode = item.Children[1];
        Assert.Equal("indented code", firstCode.Literal);
        var paragraph = item.Children[2];
        Assert.Equal("paragraph", paragraph.Literal);
        var secondCode = item.Children[3];
        Assert.Equal("more code", secondCode.Literal);

        var semanticList = Assert.IsType<OrderedListBlock>(Assert.Single(result.Document.Blocks));
        var semanticItem = Assert.Single(semanticList.Items);
        Assert.Empty(semanticItem.Content.Nodes);
        Assert.Equal(new[] { typeof(CodeBlock), typeof(ParagraphBlock), typeof(CodeBlock) }, semanticItem.NestedBlocks.Select(child => child.GetType()).ToArray());
    }

    [Fact]
    public void ParseWithSyntaxTree_CommonMark_Profile_Preserves_Empty_List_Items_Inside_A_List() {
        const string markdown = """
- foo
-
- bar
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        var list = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);
        Assert.Equal(3, list.Children.Count);

        var middleItem = list.Children[1];
        Assert.Equal(MarkdownSyntaxKind.ListItem, middleItem.Kind);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, middleItem.Children[0].Kind);
        var placeholderParagraph = Assert.Single(middleItem.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, placeholderParagraph.Kind);
        Assert.True(string.IsNullOrEmpty(placeholderParagraph.Literal));

        var semanticList = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        var semanticMiddleItem = semanticList.Items[1];
        Assert.Empty(semanticMiddleItem.Content.Nodes);
        Assert.Empty(semanticMiddleItem.AdditionalParagraphs);
        Assert.Empty(semanticMiddleItem.NestedBlocks);
    }

    [Fact]
    public void ParseWithSyntaxTree_CommonMark_Profile_Keeps_Shallowly_Indented_Sibling_List_Items_At_The_Same_Level() {
        const string markdown = """
- foo
 - bar
  - baz
   - boo
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        var list = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);
        Assert.Equal(4, list.Children.Count);
        Assert.All(list.Children, child => Assert.Equal(MarkdownSyntaxKind.ListItem, child.Kind));

        var semanticList = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        Assert.Equal(new[] { 0, 0, 0, 0 }, semanticList.Items.Select(item => item.Level).ToArray());
        Assert.All(semanticList.Items, item => Assert.Empty(item.NestedBlocks));
    }

    [Fact]
    public void ParseWithSyntaxTree_CommonMark_Profile_Represents_ListFirst_And_HeadingFirst_Items_As_Block_Children() {
        const string markdown = """
- - foo
- # Bar
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        var outerList = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, outerList.Kind);
        Assert.Equal(2, outerList.Children.Count);

        var nestedListItem = outerList.Children[0];
        Assert.Equal(MarkdownSyntaxKind.ListItem, nestedListItem.Kind);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, nestedListItem.Children[0].Kind);
        var nestedList = Assert.Single(nestedListItem.Children, child => child.Kind == MarkdownSyntaxKind.UnorderedList);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, nestedList.Kind);

        var headingItem = outerList.Children[1];
        Assert.Equal(MarkdownSyntaxKind.ListItem, headingItem.Kind);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, headingItem.Children[0].Kind);
        var heading = Assert.Single(headingItem.Children, child => child.Kind == MarkdownSyntaxKind.Heading);
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.Equal("Bar", heading.Literal);

        var semanticOuterList = Assert.IsType<UnorderedListBlock>(Assert.Single(result.Document.Blocks));
        Assert.IsType<UnorderedListBlock>(semanticOuterList.Items[0].NestedBlocks.Single());
        Assert.IsType<HeadingBlock>(semanticOuterList.Items[1].NestedBlocks.Single());
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Reference_Link_Metadata_From_Definitions() {
        var markdown = """
[Full][hero] [collapsed][] [shortcut]

[hero]: https://example.com/full "Full title"
[collapsed]: https://example.com/collapsed "Collapsed title"
[shortcut]: https://example.com/shortcut "Shortcut title"
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Equal(new[] {
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.ReferenceLinkDefinition,
            MarkdownSyntaxKind.ReferenceLinkDefinition,
            MarkdownSyntaxKind.ReferenceLinkDefinition
        }, result.SyntaxTree.Children.Select(node => node.Kind).ToArray());

        Assert.Single(result.FinalSyntaxTree.Children);

        var paragraph = result.SyntaxTree.Children[0];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineLink,
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineLink,
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineLink
        }, paragraph.Children.Select(node => node.Kind).ToArray());

        var full = paragraph.Children[0];
        Assert.Collection(full.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 1), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, node.Kind);
                Assert.Equal("Full", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, node.Kind);
                Assert.Equal("][", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 6, 1, 7), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, node.Kind);
                Assert.Equal("https://example.com/full", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 32), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTitle, node.Kind);
                Assert.Equal("Full title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 35, 3, 44), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal("]", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 12, 1, 12), node.SourceSpan);
            });

        var collapsed = paragraph.Children[2];
        Assert.Collection(collapsed.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 14, 1, 14), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, node.Kind);
                Assert.Equal("collapsed", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, node.Kind);
                Assert.Equal("][", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 24, 1, 25), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, node.Kind);
                Assert.Equal("https://example.com/collapsed", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 14, 4, 42), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTitle, node.Kind);
                Assert.Equal("Collapsed title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 45, 4, 59), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal("]", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 26, 1, 26), node.SourceSpan);
            });

        var shortcut = paragraph.Children[4];
        Assert.Collection(shortcut.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 28, 1, 28), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, node.Kind);
                Assert.Equal("shortcut", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, node.Kind);
                Assert.Equal("https://example.com/shortcut", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(5, 13, 5, 40), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTitle, node.Kind);
                Assert.Equal("Shortcut title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(5, 43, 5, 56), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal("]", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 37, 1, 37), node.SourceSpan);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Exposes_Effective_Reference_Link_Definitions_In_Source_Order() {
        var markdown = """
[beta]: https://example.com/beta "Beta title"

[alpha]: https://example.com/alpha
[beta]: https://example.com/duplicate

[alpha] [beta]
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Collection(
            result.ReferenceLinkDefinitions,
            definition => {
                Assert.Equal("beta", definition.Label);
                Assert.Equal("https://example.com/beta", definition.Url);
                Assert.Equal("Beta title", definition.Title);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 45), definition.SourceSpan);
                Assert.Equal(new MarkdownSourceSpan(1, 2, 1, 5), definition.LabelSourceSpan);
                Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 32), definition.UrlSourceSpan);
                Assert.Equal(new MarkdownSourceSpan(1, 35, 1, 44), definition.TitleSourceSpan);
            },
            definition => {
                Assert.Equal("alpha", definition.Label);
                Assert.Equal("https://example.com/alpha", definition.Url);
                Assert.Null(definition.Title);
                Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 34), definition.SourceSpan);
                Assert.Equal(new MarkdownSourceSpan(3, 2, 3, 6), definition.LabelSourceSpan);
                Assert.Equal(new MarkdownSourceSpan(3, 10, 3, 34), definition.UrlSourceSpan);
                Assert.Null(definition.TitleSourceSpan);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Reference_Image_Metadata_From_Definitions() {
        var markdown = """
See ![Badge][hero]

[hero]: https://example.com/badge.svg "Build badge"
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Equal(new[] {
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.ReferenceLinkDefinition
        }, result.SyntaxTree.Children.Select(node => node.Kind).ToArray());

        Assert.Single(result.FinalSyntaxTree.Children);

        var paragraph = result.SyntaxTree.Children[0];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineImage
        }, paragraph.Children.Select(node => node.Kind).ToArray());

        var image = paragraph.Children[1];
        Assert.Equal("https://example.com/badge.svg", image.Literal);
        Assert.Collection(image.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("![", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 6), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageAlt, node.Kind);
                Assert.Equal("Badge", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 7, 1, 11), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, node.Kind);
                Assert.Equal("][", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 12, 1, 13), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageSource, node.Kind);
                Assert.Equal("https://example.com/badge.svg", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 37), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageTitle, node.Kind);
                Assert.Equal("Build badge", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 40, 3, 50), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal("]", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 18, 1, 18), node.SourceSpan);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Reference_Definition_Syntax_Nodes_And_Position_Lookups() {
        var markdown = """
[hero]

[hero]: https://example.com/docs
  "Docs title"
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Equal(new[] {
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.ReferenceLinkDefinition
        }, result.SyntaxTree.Children.Select(node => node.Kind).ToArray());

        var definition = result.SyntaxTree.Children[1];
        Assert.Equal(new MarkdownSourceSpan(3, 1, 4, 14), definition.SourceSpan);
        Assert.Collection(definition.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 1), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkLabel, node.Kind);
                Assert.Equal("hero", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 2, 3, 5), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkSeparatorMarker, node.Kind);
                Assert.Equal("]:", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 6, 3, 7), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkUrl, node.Kind);
                Assert.Equal("https://example.com/docs", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 32), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkTitle, node.Kind);
                Assert.Equal("Docs title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 4, 4, 13), node.SourceSpan);
            });

        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkOpeningMarker, result.FindDeepestNodeAtPosition(3, 1)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkLabel, result.FindDeepestNodeAtPosition(3, 3)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkSeparatorMarker, result.FindDeepestNodeAtPosition(3, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkUrl, result.FindDeepestNodeAtPosition(3, 15)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkTitle, result.FindDeepestNodeAtPosition(4, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkDefinition, result.FindNearestBlockAtPosition(4, 6)!.Kind);
        Assert.Null(result.FindDeepestFinalNodeAtPosition(3, 15));
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Multiline_Reference_Definition_Destination_And_Title() {
        var markdown = """
[Foo bar]

[Foo bar]:
<my url>
'title'
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        Assert.Equal(new[] {
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.ReferenceLinkDefinition
        }, result.SyntaxTree.Children.Select(node => node.Kind).ToArray());

        var paragraph = result.SyntaxTree.Children[0];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        var link = Assert.Single(paragraph.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineLink, link.Kind);
        Assert.Collection(link.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 1), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, node.Kind);
                Assert.Equal("Foo bar", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, node.Kind);
                Assert.Equal("my url", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 2, 4, 7), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTitle, node.Kind);
                Assert.Equal("title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(5, 2, 5, 6), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal("]", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 9), node.SourceSpan);
            });

        var definition = result.SyntaxTree.Children[1];
        Assert.Equal(new MarkdownSourceSpan(3, 1, 5, 7), definition.SourceSpan);
        Assert.Collection(definition.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 1), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkLabel, node.Kind);
                Assert.Equal("foo bar", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 2, 3, 8), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkSeparatorMarker, node.Kind);
                Assert.Equal("]:", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 10), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkUrl, node.Kind);
                Assert.Equal("my url", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 2, 4, 7), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkTitle, node.Kind);
                Assert.Equal("title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(5, 2, 5, 6), node.SourceSpan);
            });

        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkOpeningMarker, result.FindDeepestNodeAtPosition(3, 1)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkSeparatorMarker, result.FindDeepestNodeAtPosition(3, 9)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkUrl, result.FindDeepestNodeAtPosition(4, 3)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkTitle, result.FindDeepestNodeAtPosition(5, 3)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkDefinition, result.FindNearestBlockAtPosition(5, 3)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Clears_Definition_Source_Spans_From_Final_Reference_Link_Metadata() {
        var markdown = """
[hero]: https://example.com/docs
  "Docs title"

[hero]
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        var paragraph = Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.Equal(new MarkdownSourceSpan(4, 1, 4, 6), paragraph.SourceSpan);

        var link = Assert.Single(paragraph.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineLink, link.Kind);
        Assert.Equal(new MarkdownSourceSpan(4, 1, 4, 6), link.SourceSpan);

        Assert.Collection(link.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 1, 4, 1), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, node.Kind);
                Assert.Equal("hero", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 2, 4, 5), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, node.Kind);
                Assert.Equal("https://example.com/docs", node.Literal);
                Assert.Null(node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTitle, node.Kind);
                Assert.Equal("Docs title", node.Literal);
                Assert.Null(node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal("]", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 6, 4, 6), node.SourceSpan);
            });

        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(result.FinalSyntaxTree);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Multiline_Reference_Definition_Label_Span() {
        var markdown = """
[Foo
  bar]: /url

[Baz][Foo bar]
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, MarkdownLoadOptions.CreateCommonMarkProfile());

        Assert.Equal(new[] {
            MarkdownSyntaxKind.ReferenceLinkDefinition,
            MarkdownSyntaxKind.Paragraph
        }, result.SyntaxTree.Children.Select(node => node.Kind).ToArray());

        var definition = result.SyntaxTree.Children[0];
        Assert.Equal(new MarkdownSourceSpan(1, 1, 2, 12), definition.SourceSpan);
        Assert.Collection(definition.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 1), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkLabel, node.Kind);
                Assert.Equal("foo bar", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 2, 2, 5), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkSeparatorMarker, node.Kind);
                Assert.Equal("]:", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 6, 2, 7), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ReferenceLinkUrl, node.Kind);
                Assert.Equal("/url", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 9, 2, 12), node.SourceSpan);
            });

        var paragraph = result.SyntaxTree.Children[1];
        var link = Assert.Single(paragraph.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineLink, link.Kind);
        Assert.Collection(link.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, node.Kind);
                Assert.Equal("[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 1, 4, 1), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, node.Kind);
                Assert.Equal("Baz", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineSeparatorMarker, node.Kind);
                Assert.Equal("][", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 5, 4, 6), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, node.Kind);
                Assert.Equal("/url", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 9, 2, 12), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineClosingMarker, node.Kind);
                Assert.Equal("]", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(4, 14, 4, 14), node.SourceSpan);
            });

        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkLabel, result.FindDeepestNodeAtPosition(2, 4)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkSeparatorMarker, result.FindDeepestNodeAtPosition(2, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkDefinition, result.FindNearestBlockAtPosition(2, 4)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Preserves_Source_Order_When_Reference_Definitions_Precede_Content() {
        var markdown = """
[hero]: https://example.com/docs "Docs title"

[hero]
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Equal(new[] {
            MarkdownSyntaxKind.ReferenceLinkDefinition,
            MarkdownSyntaxKind.Paragraph
        }, result.SyntaxTree.Children.Select(node => node.Kind).ToArray());

        Assert.Equal(MarkdownSyntaxKind.ReferenceLinkDefinition, result.FindNearestBlockAtPosition(1, 10)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, result.FindNearestBlockAtPosition(3, 3)!.Kind);
        Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, result.FinalSyntaxTree.Children[0].Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 6), result.FinalSyntaxTree.Children[0].SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Reconstructs_SameType_Nested_Lists() {
        var markdown = """
- parent
  - child
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var list = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);
        Assert.NotNull(list.SourceSpan);
        Assert.Equal(1, list.SourceSpan!.Value.StartLine);
        Assert.Equal(2, list.SourceSpan!.Value.EndLine);

        var parentItem = Assert.Single(list.Children);
        Assert.Equal(MarkdownSyntaxKind.ListItem, parentItem.Kind);
        Assert.NotNull(parentItem.SourceSpan);
        Assert.Equal(1, parentItem.SourceSpan!.Value.StartLine);
        Assert.Equal(2, parentItem.SourceSpan!.Value.EndLine);
        Assert.Equal(3, parentItem.Children.Count);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, parentItem.Children[0].Kind);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, parentItem.Children[1].Kind);
        Assert.Equal("parent", parentItem.Children[1].Literal);

        var nestedList = parentItem.Children[2];
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, nestedList.Kind);
        Assert.NotNull(nestedList.SourceSpan);
        Assert.Equal(2, nestedList.SourceSpan!.Value.StartLine);
        Assert.Equal(2, nestedList.SourceSpan!.Value.EndLine);
        var nestedItem = Assert.Single(nestedList.Children);
        Assert.Equal(MarkdownSyntaxKind.ListItem, nestedItem.Kind);
        Assert.NotNull(nestedItem.SourceSpan);
        Assert.Equal(2, nestedItem.SourceSpan!.Value.StartLine);
        Assert.Equal(2, nestedItem.SourceSpan!.Value.EndLine);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, nestedItem.Children[0].Kind);
        var nestedParagraph = Assert.Single(nestedItem.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, nestedParagraph.Kind);
        Assert.Equal("child", nestedParagraph.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_ListItem_Child_Spans() {
        var markdown = """
- lead
  continued

  > quoted
  > second

  trailing para
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var list = Assert.Single(result.SyntaxTree.Children);
        var item = Assert.Single(list.Children);
        Assert.Equal(MarkdownSyntaxKind.ListItem, item.Kind);
        Assert.NotNull(item.SourceSpan);
        Assert.Equal(1, item.SourceSpan!.Value.StartLine);
        Assert.Equal(7, item.SourceSpan!.Value.EndLine);
        Assert.Equal(4, item.Children.Count);

        Assert.Equal(MarkdownSyntaxKind.ListMarker, item.Children[0].Kind);

        var leadParagraph = item.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, leadParagraph.Kind);
        Assert.NotNull(leadParagraph.SourceSpan);
        Assert.Equal(1, leadParagraph.SourceSpan!.Value.StartLine);
        Assert.Equal(2, leadParagraph.SourceSpan!.Value.EndLine);
        Assert.Equal("lead continued", leadParagraph.Literal);
        var leadText = Assert.Single(leadParagraph.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineText, leadText.Kind);
        Assert.NotNull(leadText.SourceSpan);
        Assert.Equal(1, leadText.SourceSpan!.Value.StartLine);
        Assert.Equal(3, leadText.SourceSpan!.Value.StartColumn);
        Assert.Equal(2, leadText.SourceSpan!.Value.EndLine);
        Assert.Equal(11, leadText.SourceSpan!.Value.EndColumn);

        var quote = item.Children[2];
        Assert.Equal(MarkdownSyntaxKind.Quote, quote.Kind);
        Assert.NotNull(quote.SourceSpan);
        Assert.Equal(4, quote.SourceSpan!.Value.StartLine);
        Assert.Equal(5, quote.SourceSpan!.Value.EndLine);
        Assert.Equal(2, quote.Children.Count(child => child.Kind == MarkdownSyntaxKind.QuoteMarker));
        var quoteParagraph = Assert.Single(quote.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, quoteParagraph.Kind);
        Assert.NotNull(quoteParagraph.SourceSpan);
        Assert.Equal(4, quoteParagraph.SourceSpan!.Value.StartLine);
        Assert.Equal(5, quoteParagraph.SourceSpan!.Value.EndLine);

        var trailingParagraph = item.Children[3];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, trailingParagraph.Kind);
        Assert.NotNull(trailingParagraph.SourceSpan);
        Assert.Equal(7, trailingParagraph.SourceSpan!.Value.StartLine);
        Assert.Equal(7, trailingParagraph.SourceSpan!.Value.EndLine);
        Assert.Equal("trailing para", trailingParagraph.Literal);
        var trailingText = Assert.Single(trailingParagraph.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineText, trailingText.Kind);
        Assert.NotNull(trailingText.SourceSpan);
        Assert.Equal(7, trailingText.SourceSpan!.Value.StartLine);
        Assert.Equal(3, trailingText.SourceSpan!.Value.StartColumn);
        Assert.Equal(7, trailingText.SourceSpan!.Value.EndLine);
        Assert.Equal(15, trailingText.SourceSpan!.Value.EndColumn);

        var deepLead = result.FindDeepestNodeAtPosition(2, 4);
        Assert.NotNull(deepLead);
        Assert.Equal(MarkdownSyntaxKind.InlineText, deepLead!.Kind);
        Assert.Equal("lead continued", deepLead.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Loose_List_Item_Trailing_Paragraph_SourceSpans() {
        var markdown = """
- item
  continued

  trailing
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var list = Assert.Single(result.SyntaxTree.Children);
        var item = Assert.Single(list.Children);
        Assert.Equal(3, item.Children.Count);

        Assert.Equal(MarkdownSyntaxKind.ListMarker, item.Children[0].Kind);

        var lead = item.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, lead.Kind);
        Assert.Equal(1, lead.SourceSpan!.Value.StartLine);
        Assert.Equal(3, lead.SourceSpan!.Value.StartColumn);
        Assert.Equal(2, lead.SourceSpan!.Value.EndLine);
        Assert.Equal(11, lead.SourceSpan!.Value.EndColumn);

        var trailing = item.Children[2];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, trailing.Kind);
        Assert.Equal(4, trailing.SourceSpan!.Value.StartLine);
        Assert.Equal(3, trailing.SourceSpan!.Value.StartColumn);
        Assert.Equal(4, trailing.SourceSpan!.Value.EndLine);
        Assert.Equal(10, trailing.SourceSpan!.Value.EndColumn);
        var trailingText = Assert.Single(trailing.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineText, trailingText.Kind);
        Assert.Equal(3, trailingText.SourceSpan!.Value.StartColumn);
        Assert.Equal(10, trailingText.SourceSpan!.Value.EndColumn);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(4, 4)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Setext_Headings_Inside_List_Items() {
        var markdown = """
- Item title
  ----------

  body
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var list = Assert.Single(result.SyntaxTree.Children);
        var item = Assert.Single(list.Children);
        Assert.Equal(3, item.Children.Count);

        var heading = item.Children[0];
        Assert.Equal(MarkdownSyntaxKind.ListMarker, heading.Kind);

        heading = item.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.NotNull(heading.SourceSpan);
        Assert.Equal(1, heading.SourceSpan!.Value.StartLine);
        Assert.Equal(2, heading.SourceSpan!.Value.EndLine);
        Assert.Equal("Item title", heading.Literal);

        var paragraph = item.Children[2];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.NotNull(paragraph.SourceSpan);
        Assert.Equal(4, paragraph.SourceSpan!.Value.StartLine);
        Assert.Equal(4, paragraph.SourceSpan!.Value.EndLine);
        Assert.Equal("body", paragraph.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Trailing_Paragraph_After_List_Item_Setext_Heading() {
        var markdown = """
- Item title
  ----------
  body
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var list = Assert.Single(result.SyntaxTree.Children);
        var item = Assert.Single(list.Children);
        Assert.Equal(3, item.Children.Count);

        var heading = item.Children[0];
        Assert.Equal(MarkdownSyntaxKind.ListMarker, heading.Kind);

        heading = item.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.NotNull(heading.SourceSpan);
        Assert.Equal(1, heading.SourceSpan!.Value.StartLine);
        Assert.Equal(2, heading.SourceSpan!.Value.EndLine);
        Assert.Equal("Item title", heading.Literal);

        var paragraph = item.Children[2];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.NotNull(paragraph.SourceSpan);
        Assert.Equal(3, paragraph.SourceSpan!.Value.StartLine);
        Assert.Equal(3, paragraph.SourceSpan!.Value.EndLine);
        Assert.Equal("body", paragraph.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Separates_Blank_Line_Before_List_Item_Setext_Heading() {
        var markdown = """
- Item

  Heading
  -------
  body
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var list = Assert.Single(result.SyntaxTree.Children);
        var item = Assert.Single(list.Children);
        Assert.Equal(4, item.Children.Count);

        var firstParagraph = item.Children[0];
        Assert.Equal(MarkdownSyntaxKind.ListMarker, firstParagraph.Kind);

        firstParagraph = item.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, firstParagraph.Kind);
        Assert.NotNull(firstParagraph.SourceSpan);
        Assert.Equal(1, firstParagraph.SourceSpan!.Value.StartLine);
        Assert.Equal(1, firstParagraph.SourceSpan!.Value.EndLine);
        Assert.Equal("Item", firstParagraph.Literal);

        var heading = item.Children[2];
        Assert.Equal(MarkdownSyntaxKind.Heading, heading.Kind);
        Assert.NotNull(heading.SourceSpan);
        Assert.Equal(3, heading.SourceSpan!.Value.StartLine);
        Assert.Equal(4, heading.SourceSpan!.Value.EndLine);
        Assert.Equal("Heading", heading.Literal);

        var trailingParagraph = item.Children[3];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, trailingParagraph.Kind);
        Assert.NotNull(trailingParagraph.SourceSpan);
        Assert.Equal(5, trailingParagraph.SourceSpan!.Value.StartLine);
        Assert.Equal(5, trailingParagraph.SourceSpan!.Value.EndLine);
        Assert.Equal("body", trailingParagraph.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Nested_Quote_Child_Spans() {
        var markdown = """
> quoted
> second
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var quote = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Quote, quote.Kind);
        Assert.Equal(2, quote.Children.Count(child => child.Kind == MarkdownSyntaxKind.QuoteMarker));
        var paragraph = Assert.Single(quote.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.NotNull(paragraph.SourceSpan);
        Assert.Equal(1, paragraph.SourceSpan!.Value.StartLine);
        Assert.Equal(2, paragraph.SourceSpan!.Value.EndLine);
        Assert.Equal(3, paragraph.SourceSpan!.Value.StartColumn);
        Assert.Equal(8, paragraph.SourceSpan!.Value.EndColumn);
        Assert.Equal("quoted second", paragraph.Literal);
        var text = Assert.Single(paragraph.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineText, text.Kind);
        Assert.NotNull(text.SourceSpan);
        Assert.Equal(1, text.SourceSpan!.Value.StartLine);
        Assert.Equal(3, text.SourceSpan!.Value.StartColumn);
        Assert.Equal(2, text.SourceSpan!.Value.EndLine);
        Assert.Equal(8, text.SourceSpan!.Value.EndColumn);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(2, 4)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Assigns_Absolute_SourceSpans_To_Nested_Quote_ObjectModel() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
> quoted
> second
""");

        var quote = Assert.IsType<QuoteBlock>(Assert.Single(result.Document.Blocks));
        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(quote.ChildBlocks));

        Assert.Equal(new MarkdownSourceSpan(1, 3, 2, 8), paragraph.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Binds_Nested_Quote_Syntax_To_The_Same_Child_Block_Instances() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
> quoted
> second
""");

        var quoteSyntax = Assert.Single(result.SyntaxTree.Children);
        var quoteBlock = Assert.IsType<QuoteBlock>(Assert.Single(result.Document.Blocks));
        var paragraphBlock = Assert.IsType<ParagraphBlock>(Assert.Single(quoteBlock.ChildBlocks));
        Assert.Equal(2, quoteSyntax.Children.Count(child => child.Kind == MarkdownSyntaxKind.QuoteMarker));
        var paragraphSyntax = Assert.Single(quoteSyntax.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);

        Assert.Same(paragraphBlock, paragraphSyntax.AssociatedObject);
    }

    [Fact]
    public void QuoteBlock_SyntaxChild_Owner_Interface_Rebuilds_When_Children_Change() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
> original
> second
""");

        var quoteBlock = Assert.IsType<QuoteBlock>(Assert.Single(result.Document.Blocks));
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)quoteBlock).ProvidedSyntaxChildren;
        Assert.NotNull(providedChildren);
        var oldParagraph = Assert.IsType<ParagraphBlock>(Assert.Single(quoteBlock.ChildBlocks));
        var replacement = new ParagraphBlock(new InlineSequence().Text("replacement"));

        quoteBlock.ChildBlocks.Clear();
        quoteBlock.ChildBlocks.Add(replacement);

        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)quoteBlock).BuildOwnedSyntaxChildren();
        var rebuiltSyntaxTree = OfficeIMO.Markdown.MarkdownReader.BuildSyntaxTree(result.Document);
        var rebuiltQuote = Assert.Single(rebuiltSyntaxTree.Children);
        Assert.Equal(2, rebuiltQuote.Children.Count(child => child.Kind == MarkdownSyntaxKind.QuoteMarker));
        var rebuiltParagraph = Assert.Single(rebuiltQuote.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);

        Assert.NotSame(oldParagraph, replacement);
        Assert.NotSame(providedChildren![0], ownedChildren[0]);
        Assert.Same(replacement, Assert.Single(ownedChildren).AssociatedObject);
        Assert.Same(quoteBlock, rebuiltQuote.AssociatedObject);
        Assert.Same(replacement, rebuiltParagraph.AssociatedObject);
        Assert.Equal("replacement", rebuiltParagraph.Literal);
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(rebuiltSyntaxTree);
    }

    [Fact]
    public void QuoteBlock_SyntaxChild_Owner_Interface_Drops_Stale_Cached_Children_After_Public_Projection_Changes() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
> intro
>
> - first
""");

        var quoteBlock = Assert.IsType<QuoteBlock>(Assert.Single(result.Document.Blocks));
        var listBlock = Assert.IsType<UnorderedListBlock>(quoteBlock.ChildBlocks[1]);
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)quoteBlock).ProvidedSyntaxChildren;
        var originalListSyntax = Assert.Single(providedChildren!, child => child.Kind == MarkdownSyntaxKind.UnorderedList);

        quoteBlock.ChildBlocks.RemoveAt(0);

        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)quoteBlock).BuildOwnedSyntaxChildren();

        Assert.Equal(new[] { MarkdownSyntaxKind.UnorderedList }, ownedChildren.Select(child => child.Kind).ToArray());
        Assert.Same(listBlock, ownedChildren[0].AssociatedObject);
        Assert.Equal(originalListSyntax.SourceSpan, ownedChildren[0].SourceSpan);
        Assert.DoesNotContain(ownedChildren, child => child.Kind == MarkdownSyntaxKind.Paragraph && child.Literal == "intro");
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Rebuilds_Final_Quote_Syntax_After_Nested_Transform() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteNestedParagraphsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
> original
> second
""", options);

        Assert.Equal("original second", result.FindDeepestNodeAtPosition(1, 4)!.Literal);

        var finalQuoteBlock = Assert.IsType<QuoteBlock>(Assert.Single(result.Document.Blocks));
        var finalQuoteParagraphBlock = Assert.IsType<ParagraphBlock>(Assert.Single(finalQuoteBlock.ChildBlocks));
        var finalQuote = Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(2, finalQuote.Children.Count(child => child.Kind == MarkdownSyntaxKind.QuoteMarker));
        var finalParagraph = Assert.Single(finalQuote.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);
        var finalText = Assert.Single(finalParagraph.Children);

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalQuoteBlock, finalQuote.AssociatedObject);
        Assert.Same(finalQuoteParagraphBlock, finalParagraph.AssociatedObject);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 2, 8), finalParagraph.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 2, 8), Assert.IsType<ParagraphBlock>(finalParagraph.AssociatedObject).SourceSpan);
        Assert.Equal("rewritten", finalParagraph.Literal);
        Assert.Equal("rewritten", finalText.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Absolute_SourceSpans_On_Rewritten_Nested_Quote_Blocks() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteNestedParagraphsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
> original
> second
""", options);

        var quote = Assert.IsType<QuoteBlock>(Assert.Single(result.Document.Blocks));
        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(quote.ChildBlocks));

        Assert.Equal(new MarkdownSourceSpan(1, 3, 2, 8), paragraph.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_ListItem_Spans_Inside_Quotes() {
        var markdown = """
> intro
>
> - item
>   continued
>
>   trailing
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var quote = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Quote, quote.Kind);
        Assert.Equal(6, quote.Children.Count(child => child.Kind == MarkdownSyntaxKind.QuoteMarker));

        var list = Assert.Single(quote.Children, child => child.Kind == MarkdownSyntaxKind.UnorderedList);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);
        Assert.NotNull(list.SourceSpan);
        Assert.Equal(3, list.SourceSpan!.Value.StartLine);
        Assert.Equal(6, list.SourceSpan!.Value.EndLine);

        var item = Assert.Single(list.Children);
        Assert.Equal(MarkdownSyntaxKind.ListItem, item.Kind);
        Assert.NotNull(item.SourceSpan);
        Assert.Equal(3, item.SourceSpan!.Value.StartLine);
        Assert.Equal(6, item.SourceSpan!.Value.EndLine);

        Assert.Equal(MarkdownSyntaxKind.ListMarker, item.Children[0].Kind);

        var lead = item.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, lead.Kind);
        Assert.NotNull(lead.SourceSpan);
        Assert.Equal(3, lead.SourceSpan!.Value.StartLine);
        Assert.Equal(4, lead.SourceSpan!.Value.EndLine);
        Assert.Equal(5, lead.SourceSpan!.Value.StartColumn);
        Assert.Equal(13, lead.SourceSpan!.Value.EndColumn);
        var leadText = Assert.Single(lead.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineText, leadText.Kind);
        Assert.Equal(5, leadText.SourceSpan!.Value.StartColumn);
        Assert.Equal(13, leadText.SourceSpan!.Value.EndColumn);

        var trailing = item.Children[2];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, trailing.Kind);
        Assert.NotNull(trailing.SourceSpan);
        Assert.Equal(6, trailing.SourceSpan!.Value.StartLine);
        Assert.Equal(6, trailing.SourceSpan!.Value.EndLine);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Nested_Callout_Child_Spans() {
        var markdown = """
> [!NOTE] Title
> body
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var callout = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Callout, callout.Kind);
        Assert.Equal("note:Title", callout.Literal);
        Assert.Equal(5, callout.Children.Count);

        var openingMarker = callout.Children[0];
        Assert.Equal(MarkdownSyntaxKind.CalloutOpeningMarker, openingMarker.Kind);
        Assert.Equal("[!", openingMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 4), openingMarker.SourceSpan);

        var kind = callout.Children[1];
        Assert.Equal(MarkdownSyntaxKind.CalloutKind, kind.Kind);
        Assert.Equal("note", kind.Literal);
        Assert.NotNull(kind.SourceSpan);
        Assert.Equal(1, kind.SourceSpan!.Value.StartLine);
        Assert.Equal(1, kind.SourceSpan!.Value.EndLine);
        Assert.Equal(5, kind.SourceSpan!.Value.StartColumn);
        Assert.Equal(8, kind.SourceSpan!.Value.EndColumn);

        var semanticCallout = Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks));
        Assert.Equal(openingMarker.SourceSpan, semanticCallout.OpeningMarkerSourceSpan);
        Assert.Equal(kind.SourceSpan, semanticCallout.KindSourceSpan);

        var closingMarker = callout.Children[2];
        Assert.Equal(MarkdownSyntaxKind.CalloutClosingMarker, closingMarker.Kind);
        Assert.Equal("]", closingMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 9), closingMarker.SourceSpan);
        Assert.Equal(closingMarker.SourceSpan, semanticCallout.ClosingMarkerSourceSpan);

        var title = callout.Children[3];
        Assert.Equal(MarkdownSyntaxKind.CalloutTitle, title.Kind);
        Assert.Equal("Title", title.Literal);
        Assert.Same(semanticCallout.TitleInlines, title.AssociatedObject);
        Assert.NotNull(title.SourceSpan);
        Assert.Equal(1, title.SourceSpan!.Value.StartLine);
        Assert.Equal(1, title.SourceSpan!.Value.EndLine);
        Assert.Equal(11, title.SourceSpan!.Value.StartColumn);
        Assert.Equal(15, title.SourceSpan!.Value.EndColumn);

        var titleText = Assert.Single(title.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineText, titleText.Kind);
        Assert.NotNull(titleText.SourceSpan);
        Assert.Equal(11, titleText.SourceSpan!.Value.StartColumn);
        Assert.Equal(15, titleText.SourceSpan!.Value.EndColumn);

        var paragraph = callout.Children[4];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.NotNull(paragraph.SourceSpan);
        Assert.Equal(2, paragraph.SourceSpan!.Value.StartLine);
        Assert.Equal(2, paragraph.SourceSpan!.Value.EndLine);
        Assert.Equal(3, paragraph.SourceSpan!.Value.StartColumn);
        Assert.Equal(6, paragraph.SourceSpan!.Value.EndColumn);
        Assert.Equal("body", paragraph.Literal);
        var text = Assert.Single(paragraph.Children);
        Assert.Equal(MarkdownSyntaxKind.InlineText, text.Kind);
        Assert.Equal(3, text.SourceSpan!.Value.StartColumn);
        Assert.Equal(6, text.SourceSpan!.Value.EndColumn);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(2, 4)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Assigns_Absolute_SourceSpans_To_Nested_Callout_ObjectModel() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
> [!NOTE] Title
> body
""");

        var callout = Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks));
        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(callout.ChildBlocks));

        Assert.Equal(new MarkdownSourceSpan(2, 3, 2, 6), paragraph.SourceSpan);
    }

    [Fact]
    public void CalloutBlock_SyntaxChild_Owner_Interface_Clones_Parsed_Body_SyntaxChildren() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
> [!NOTE] Title
> body
>
> - first
""");

        var callout = Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks));
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)callout).ProvidedSyntaxChildren;
        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)callout).BuildOwnedSyntaxChildren();

        Assert.NotNull(providedChildren);
        Assert.Equal(new[] { MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.UnorderedList }, providedChildren!.Select(child => child.Kind).ToArray());
        Assert.Equal(providedChildren.Count, ownedChildren.Count);
        Assert.NotSame(providedChildren[0], ownedChildren[0]);
        Assert.NotSame(providedChildren[1], ownedChildren[1]);
        Assert.Equal(providedChildren[0].SourceSpan, ownedChildren[0].SourceSpan);
        Assert.Equal(providedChildren[1].SourceSpan, ownedChildren[1].SourceSpan);
        Assert.Same(callout.ChildBlocks[0], ownedChildren[0].AssociatedObject);
        Assert.Same(callout.ChildBlocks[1], ownedChildren[1].AssociatedObject);
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(((ISyntaxMarkdownBlock)callout).BuildSyntaxNode(result.FinalSyntaxTree.Children[0].SourceSpan));
    }

    [Fact]
    public void CalloutBlock_SyntaxChild_Owner_Interface_Drops_Stale_Cached_Children_After_Body_Projection_Changes() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
> [!NOTE] Title
> body
>
> - first
""");

        var callout = Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks));
        var listBlock = Assert.IsType<UnorderedListBlock>(callout.ChildBlocks[1]);
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)callout).ProvidedSyntaxChildren;
        var originalListSyntax = Assert.Single(providedChildren!, child => child.Kind == MarkdownSyntaxKind.UnorderedList);
        var rebuiltCallout = new CalloutBlock(
            callout.Kind,
            callout.TitleInlines,
            new IMarkdownBlock[] { listBlock },
            providedChildren);

        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)rebuiltCallout).BuildOwnedSyntaxChildren();

        Assert.Equal(new[] { MarkdownSyntaxKind.UnorderedList }, ownedChildren.Select(child => child.Kind).ToArray());
        Assert.Same(listBlock, ownedChildren[0].AssociatedObject);
        Assert.Equal(originalListSyntax.SourceSpan, ownedChildren[0].SourceSpan);
        Assert.DoesNotContain(ownedChildren, child => child.Kind == MarkdownSyntaxKind.Paragraph && child.Literal == "body");
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(((ISyntaxMarkdownBlock)rebuiltCallout).BuildSyntaxNode(result.FinalSyntaxTree.Children[0].SourceSpan));
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Rebuilds_Final_Callout_Syntax_After_Nested_Transform() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteNestedParagraphsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
> [!NOTE] Title
> original
""", options);

        Assert.Equal("original", result.FindDeepestNodeAtPosition(2, 4)!.Literal);

        var finalCalloutBlock = Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks));
        var finalCalloutParagraphBlock = Assert.IsType<ParagraphBlock>(Assert.Single(finalCalloutBlock.ChildBlocks));
        var finalCallout = Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(5, finalCallout.Children.Count);
        var finalKind = finalCallout.Children[1];
        Assert.Equal(MarkdownSyntaxKind.CalloutKind, finalKind.Kind);
        Assert.Equal("note", finalKind.Literal);
        var finalTitle = finalCallout.Children[3];
        Assert.Equal(MarkdownSyntaxKind.CalloutTitle, finalTitle.Kind);
        Assert.Equal("Title", finalTitle.Literal);
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalCalloutBlock, finalCallout.AssociatedObject);
        Assert.Same(finalCalloutBlock.TitleInlines, finalTitle.AssociatedObject);
        var finalParagraph = finalCallout.Children[4];
        var finalText = Assert.Single(finalParagraph.Children);

        Assert.Same(finalCalloutParagraphBlock, finalParagraph.AssociatedObject);
        Assert.Equal(new MarkdownSourceSpan(2, 3, 2, 10), finalParagraph.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(2, 3, 2, 10), Assert.IsType<ParagraphBlock>(finalParagraph.AssociatedObject).SourceSpan);
        Assert.Equal("rewritten", finalParagraph.Literal);
        Assert.Equal("rewritten", finalText.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Absolute_SourceSpans_On_Rewritten_Nested_Callout_Blocks() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteNestedParagraphsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
> [!NOTE] Title
> original
""", options);

        var callout = Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks));
        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(callout.ChildBlocks));

        Assert.Equal(new MarkdownSourceSpan(2, 3, 2, 10), paragraph.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_ListItem_Spans_Inside_Callouts() {
        var markdown = """
> [!TIP] Title
> - item
>   continued
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var callout = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Callout, callout.Kind);
        Assert.Equal(MarkdownSyntaxKind.CalloutOpeningMarker, callout.Children[0].Kind);
        Assert.Equal(MarkdownSyntaxKind.CalloutKind, callout.Children[1].Kind);
        Assert.Equal(MarkdownSyntaxKind.CalloutClosingMarker, callout.Children[2].Kind);
        Assert.Equal(MarkdownSyntaxKind.CalloutTitle, callout.Children[3].Kind);
        var list = callout.Children[4];
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);
        Assert.NotNull(list.SourceSpan);
        Assert.Equal(2, list.SourceSpan!.Value.StartLine);
        Assert.Equal(3, list.SourceSpan!.Value.EndLine);

        var item = Assert.Single(list.Children);
        Assert.Equal(MarkdownSyntaxKind.ListItem, item.Kind);
        Assert.NotNull(item.SourceSpan);
        Assert.Equal(2, item.SourceSpan!.Value.StartLine);
        Assert.Equal(3, item.SourceSpan!.Value.EndLine);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, item.Children[0].Kind);
        var lead = Assert.Single(item.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, lead.Kind);
        Assert.Equal(5, lead.SourceSpan!.Value.StartColumn);
        Assert.Equal(13, lead.SourceSpan!.Value.EndColumn);
    }

    [Fact]
    public void ParseWithSyntaxTree_Preserves_Callout_Title_Inline_Markup_In_Literal() {
        var markdown = """
> [!NOTE] Title with **strong** [link](https://example.com)
> body
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var callout = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Callout, callout.Kind);
        Assert.Equal("note:Title with **strong** [link](https://example.com)", callout.Literal);
        Assert.Equal(MarkdownSyntaxKind.CalloutOpeningMarker, callout.Children[0].Kind);
        Assert.Equal(MarkdownSyntaxKind.CalloutKind, callout.Children[1].Kind);
        Assert.Equal("note", callout.Children[1].Literal);
        Assert.Equal(MarkdownSyntaxKind.CalloutClosingMarker, callout.Children[2].Kind);
        var title = callout.Children[3];
        Assert.Equal(MarkdownSyntaxKind.CalloutTitle, title.Kind);
        Assert.Equal("Title with **strong** [link](https://example.com)", title.Literal);
        Assert.Same(Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks)).TitleInlines, title.AssociatedObject);
    }

    [Fact]
    public void ParseWithSyntaxTree_Emits_Callout_Kind_Without_Title_Node_For_Untitled_Callouts() {
        var markdown = """
> [!TIP]
> body
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var callout = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Callout, callout.Kind);
        Assert.Equal("tip", callout.Literal);
        Assert.Equal(4, callout.Children.Count);

        var openingMarker = callout.Children[0];
        Assert.Equal(MarkdownSyntaxKind.CalloutOpeningMarker, openingMarker.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 4), openingMarker.SourceSpan);

        var kind = callout.Children[1];
        Assert.Equal(MarkdownSyntaxKind.CalloutKind, kind.Kind);
        Assert.Equal("tip", kind.Literal);
        Assert.NotNull(kind.SourceSpan);
        Assert.Equal(5, kind.SourceSpan!.Value.StartColumn);
        Assert.Equal(7, kind.SourceSpan!.Value.EndColumn);

        var closingMarker = callout.Children[2];
        Assert.Equal(MarkdownSyntaxKind.CalloutClosingMarker, closingMarker.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 8, 1, 8), closingMarker.SourceSpan);

        var paragraph = callout.Children[3];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.Equal("body", paragraph.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Callout_LazyContinuation_Body_SourceSpans() {
        var markdown = """
> [!NOTE]
Lazy body
> quoted tail
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var callout = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Callout, callout.Kind);
        Assert.Equal(4, callout.Children.Count);
        Assert.Equal(MarkdownSyntaxKind.CalloutOpeningMarker, callout.Children[0].Kind);
        Assert.Equal(MarkdownSyntaxKind.CalloutKind, callout.Children[1].Kind);
        Assert.Equal(MarkdownSyntaxKind.CalloutClosingMarker, callout.Children[2].Kind);

        var paragraph = callout.Children[3];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, paragraph.Kind);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 3, 13), paragraph.SourceSpan);

        var semanticCallout = Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks));
        var semanticParagraph = Assert.IsType<ParagraphBlock>(Assert.Single(semanticCallout.ChildBlocks));
        Assert.Same(semanticParagraph, paragraph.AssociatedObject);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 3, 13), semanticParagraph.SourceSpan);

        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(2, 5)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(3, 5)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Definition_List_Group_Spans() {
        var markdown = """
Term: Definition
Other: Another
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var definitionList = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.DefinitionList, definitionList.Kind);
        Assert.NotNull(definitionList.SourceSpan);
        Assert.Equal(1, definitionList.SourceSpan!.Value.StartLine);
        Assert.Equal(2, definitionList.SourceSpan!.Value.EndLine);

        Assert.Equal(2, definitionList.Children.Count);

        var firstGroup = definitionList.Children[0];
        Assert.Equal(MarkdownSyntaxKind.DefinitionGroup, firstGroup.Kind);
        Assert.NotNull(firstGroup.SourceSpan);
        Assert.Equal(1, firstGroup.SourceSpan!.Value.StartLine);
        Assert.Equal(1, firstGroup.SourceSpan!.Value.EndLine);
        Assert.Null(firstGroup.Literal);
        Assert.Equal(3, firstGroup.Children.Count);

        var firstTerm = firstGroup.Children[0];
        Assert.Equal(MarkdownSyntaxKind.DefinitionTerm, firstTerm.Kind);
        Assert.NotNull(firstTerm.SourceSpan);
        Assert.Equal(1, firstTerm.SourceSpan!.Value.StartLine);
        Assert.Equal(1, firstTerm.SourceSpan!.Value.EndLine);
        Assert.Equal("Term", firstTerm.Literal);

        var firstMarker = firstGroup.Children[1];
        Assert.Equal(MarkdownSyntaxKind.DefinitionMarker, firstMarker.Kind);
        Assert.Equal(":", firstMarker.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 5), firstMarker.SourceSpan);

        var firstValue = firstGroup.Children[2];
        Assert.Equal(MarkdownSyntaxKind.DefinitionValue, firstValue.Kind);
        Assert.NotNull(firstValue.SourceSpan);
        Assert.Equal(1, firstValue.SourceSpan!.Value.StartLine);
        Assert.Equal(1, firstValue.SourceSpan!.Value.EndLine);
        Assert.Equal("Definition", firstValue.Literal);

        var firstDefinition = Assert.Single(firstValue.Children);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, firstDefinition.Kind);
        Assert.NotNull(firstDefinition.SourceSpan);
        Assert.Equal(1, firstDefinition.SourceSpan!.Value.StartLine);
        Assert.Equal(1, firstDefinition.SourceSpan!.Value.EndLine);
        Assert.Equal("Definition", firstDefinition.Literal);

        var definitionListBlock = Assert.IsType<DefinitionListBlock>(Assert.Single(result.Document.Blocks));
        var semanticFirstGroup = definitionListBlock.Groups[0];
        var semanticFirstValue = Assert.Single(semanticFirstGroup.Definitions);

        Assert.Same(definitionListBlock, definitionList.AssociatedObject);
        Assert.Same(semanticFirstGroup, firstGroup.AssociatedObject);
        Assert.Same(semanticFirstValue, firstValue.AssociatedObject);
        Assert.Equal(firstGroup.SourceSpan, semanticFirstGroup.SourceSpan);
        Assert.Equal(firstValue.SourceSpan, semanticFirstValue.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Definition_List_Inline_Structure_And_Position_Lookups() {
        var markdown = """
**Term**: Use [docs](https://example.com)
Other: `code`
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var definitionList = Assert.Single(result.SyntaxTree.Children);
        var firstGroup = definitionList.Children[0];
        var firstTerm = firstGroup.Children[0];
        var firstMarker = firstGroup.Children[1];
        var firstValue = firstGroup.Children[2];
        var firstParagraph = Assert.Single(firstValue.Children);

        Assert.Equal(new[] { MarkdownSyntaxKind.InlineStrong }, firstTerm.Children.Select(node => node.Kind).ToArray());
        Assert.Equal(1, firstTerm.SourceSpan!.Value.StartColumn);
        Assert.Equal(8, firstTerm.SourceSpan!.Value.EndColumn);
        Assert.Equal(1, firstTerm.Children[0].SourceSpan!.Value.StartColumn);
        Assert.Equal(8, firstTerm.Children[0].SourceSpan!.Value.EndColumn);
        Assert.Equal(MarkdownSyntaxKind.InlineOpeningMarker, result.FindDeepestNodeAtPosition(1, 1)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.DefinitionMarker, firstMarker.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 9), firstMarker.SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.DefinitionMarker, result.FindDeepestNodeAtPosition(1, 9)!.Kind);

        Assert.Equal(new[] {
            MarkdownSyntaxKind.InlineText,
            MarkdownSyntaxKind.InlineLink
        }, firstParagraph.Children.Select(node => node.Kind).ToArray());
        Assert.Equal(11, firstValue.SourceSpan!.Value.StartColumn);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(1, 4)!.Kind);
        Assert.Equal("https://example.com", result.FindDeepestNodeAtPosition(1, 25)!.Literal);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.DefinitionList,
            MarkdownSyntaxKind.DefinitionGroup,
            MarkdownSyntaxKind.DefinitionValue,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineLink,
            MarkdownSyntaxKind.InlineLinkTarget
        }, result.FindNodePathAtPosition(1, 25).Select(node => node.Kind).ToArray());
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Rebuilds_Final_Definition_List_Syntax_After_Transform() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteDefinitionListDefinitionsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
Term: original
Other: second
""", options);

        Assert.Equal("original", result.FindDeepestNodeAtPosition(1, 7)!.Literal);

        var finalDefinitionList = Assert.Single(result.FinalSyntaxTree.Children);
        var finalFirstGroup = finalDefinitionList.Children[0];
        var finalMarker = finalFirstGroup.Children.Single(child => child.Kind == MarkdownSyntaxKind.DefinitionMarker);
        var finalValue = finalFirstGroup.Children.Single(child => child.Kind == MarkdownSyntaxKind.DefinitionValue);
        var finalParagraph = Assert.Single(finalValue.Children);
        var finalText = Assert.Single(finalParagraph.Children);

        Assert.Equal(":", finalMarker.Literal);
        Assert.Null(finalMarker.SourceSpan);
        Assert.True(finalMarker.IsGenerated);
        Assert.Equal("rewritten", finalValue.Literal);
        Assert.Equal("rewritten", finalParagraph.Literal);
        Assert.Equal("rewritten", finalText.Literal);
        Assert.True(finalParagraph.IsGenerated);

        var finalDefinitionListBlock = Assert.IsType<DefinitionListBlock>(Assert.Single(result.Document.Blocks));
        var finalSemanticGroup = finalDefinitionListBlock.Groups[0];
        var finalSemanticValue = Assert.Single(finalSemanticGroup.Definitions);
        var finalSemanticParagraph = Assert.IsType<ParagraphBlock>(Assert.Single(finalSemanticValue.ChildBlocks));

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalDefinitionListBlock, finalDefinitionList.AssociatedObject);
        Assert.Same(finalSemanticGroup, finalFirstGroup.AssociatedObject);
        Assert.Same(finalSemanticValue, finalValue.AssociatedObject);
        Assert.Same(finalSemanticParagraph, finalParagraph.AssociatedObject);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Multiline_Definition_List_Body_Spans_And_Nested_Blocks() {
        var markdown = """
Term: Intro

  - first
  - second
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var definitionList = Assert.Single(result.SyntaxTree.Children);
        var group = Assert.Single(definitionList.Children);
        var value = group.Children.Single(child => child.Kind == MarkdownSyntaxKind.DefinitionValue);

        Assert.Equal(2, value.Children.Count);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, value.Children[0].Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 7, 1, 11), value.Children[0].SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, value.Children[1].Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 4, 10), value.Children[1].SourceSpan);

        Assert.Equal("first", result.FindDeepestNodeAtPosition(3, 5)!.Literal);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.DefinitionList,
            MarkdownSyntaxKind.DefinitionGroup,
            MarkdownSyntaxKind.DefinitionValue,
            MarkdownSyntaxKind.UnorderedList,
            MarkdownSyntaxKind.ListItem,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineText
        }, result.FindNodePathAtPosition(3, 5).Select(node => node.Kind).ToArray());
    }

    [Fact]
    public void DefinitionList_ChildBlocks_Expose_Definition_Body_Blocks_As_Public_Ast_Projection() {
        var document = OfficeIMO.Markdown.MarkdownDocument.Parse("""
Term: Intro

  - first
  - second
""");

        var definitionList = Assert.IsType<DefinitionListBlock>(Assert.Single(document.Blocks));
        var definition = Assert.Single(Assert.Single(definitionList.Groups).Definitions);

        Assert.Equal(2, definitionList.ChildBlocks.Count);
        Assert.Same(definition.ChildBlocks[0], definitionList.ChildBlocks[0]);
        Assert.Same(definition.ChildBlocks[1], definitionList.ChildBlocks[1]);
        Assert.IsType<ParagraphBlock>(definitionList.ChildBlocks[0]);
        Assert.IsType<UnorderedListBlock>(definitionList.ChildBlocks[1]);
        Assert.Equal(
            definitionList.ChildBlocks,
            ((IChildMarkdownBlockContainer)definitionList).ChildBlocks);
    }

    [Fact]
    public void DefinitionList_SyntaxChild_Owner_Interface_Uses_Parsed_Groups() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
Term: Intro

  - first
  - second
""");

        var definitionList = Assert.IsType<DefinitionListBlock>(Assert.Single(result.Document.Blocks));
        var group = Assert.Single(definitionList.Groups);
        var definition = Assert.Single(group.Definitions);
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)definitionList).ProvidedSyntaxChildren;
        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)definitionList).BuildOwnedSyntaxChildren();
        var finalDefinitionList = Assert.Single(result.FinalSyntaxTree.Children);

        Assert.NotNull(providedChildren);
        var providedGroup = Assert.Single(providedChildren!);
        var ownedGroup = Assert.Single(ownedChildren);
        var providedDefinition = providedGroup.Children.Single(child => child.Kind == MarkdownSyntaxKind.DefinitionValue);
        var ownedDefinition = ownedGroup.Children.Single(child => child.Kind == MarkdownSyntaxKind.DefinitionValue);

        Assert.Equal(MarkdownSyntaxKind.DefinitionGroup, providedGroup.Kind);
        Assert.Same(group, providedGroup.AssociatedObject);
        Assert.Same(definition, providedDefinition.AssociatedObject);
        Assert.NotSame(providedGroup, ownedGroup);
        Assert.Equal(providedGroup.SourceSpan, ownedGroup.SourceSpan);
        Assert.Same(group, ownedGroup.AssociatedObject);
        Assert.Same(definition, ownedDefinition.AssociatedObject);
        Assert.Equal(
            ownedChildren.Select(child => child.Kind),
            finalDefinitionList.Children.Select(child => child.Kind));
        Assert.Equal(
            definitionList.ChildBlocks,
            ((IChildMarkdownBlockContainer)definitionList).ChildBlocks);
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
    }

    [Fact]
    public void DefinitionList_SyntaxChild_Owner_Interface_Drops_Stale_Definition_Body_Children_After_Public_Projection_Changes() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
Term: Intro

  - first
  - second
""");

        var definitionList = Assert.IsType<DefinitionListBlock>(Assert.Single(result.Document.Blocks));
        var group = Assert.Single(definitionList.Groups);
        var definition = Assert.Single(group.Definitions);
        var listBlock = Assert.IsType<UnorderedListBlock>(definition.ChildBlocks[1]);
        var providedGroup = Assert.Single(definitionList.SyntaxItems);
        var providedDefinitionValue = providedGroup.Children.Single(child => child.Kind == MarkdownSyntaxKind.DefinitionValue);
        var originalListSyntax = Assert.Single(providedDefinitionValue.Children, child => child.Kind == MarkdownSyntaxKind.UnorderedList);

        definition.ChildBlocks.RemoveAt(0);

        var ownedGroup = Assert.Single(((IOwnedSyntaxChildrenMarkdownBlock)definitionList).BuildOwnedSyntaxChildren());
        var ownedDefinitionValue = ownedGroup.Children.Single(child => child.Kind == MarkdownSyntaxKind.DefinitionValue);
        var ownedChildren = ownedDefinitionValue.Children;

        Assert.NotSame(providedGroup, ownedGroup);
        Assert.Same(group, ownedGroup.AssociatedObject);
        Assert.Same(definition, ownedDefinitionValue.AssociatedObject);
        Assert.Equal(new[] { MarkdownSyntaxKind.UnorderedList }, ownedChildren.Select(child => child.Kind).ToArray());
        Assert.Same(listBlock, ownedChildren[0].AssociatedObject);
        Assert.Equal(originalListSyntax.SourceSpan, ownedChildren[0].SourceSpan);
        Assert.DoesNotContain(ownedChildren, child => child.Kind == MarkdownSyntaxKind.Paragraph && child.Literal == "Intro");
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(OfficeIMO.Markdown.MarkdownReader.BuildSyntaxTree(result.Document));
    }

    [Fact]
    public void ParseWithSyntaxTree_Maps_SourceSpans_To_Representative_Semantic_Object_Graph() {
        var markdown = """
# Title

> - quoted
>   continued

Term: Intro

  - first
  - second

| Name | Notes |
| --- | --- |
| One | Intro<br><br>- nested |

```csharp
Console.WriteLine("hi");
```

```mermaid
graph TD;
```

Lead[^1]

[^1]: footnote
""";

        var options = new MarkdownLoadOptions();
        options.FencedBlockExtensions.Add(new MarkdownFencedBlockExtension(
            "mermaid",
            new[] { "mermaid" },
            context => new SemanticFencedBlock(MarkdownSemanticKinds.Mermaid, context.InfoString, context.Content, context.Caption)));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);

        var heading = Assert.IsType<HeadingBlock>(result.Document.Blocks[0]);
        var quote = Assert.IsType<QuoteBlock>(result.Document.Blocks[1]);
        var quoteList = Assert.IsType<UnorderedListBlock>(Assert.Single(quote.ChildBlocks));
        var quoteItem = Assert.Single(quoteList.Items);
        var quoteParagraph = Assert.Single(quoteItem.ParagraphBlocks);

        var definitionList = Assert.IsType<DefinitionListBlock>(result.Document.Blocks[2]);
        var definitionGroup = Assert.Single(definitionList.Groups);
        var definitionTerm = Assert.Single(definitionGroup.TermItems);
        var definition = Assert.Single(definitionGroup.Definitions);
        var definitionParagraph = Assert.IsType<ParagraphBlock>(definition.ChildBlocks[0]);
        var definitionListBlock = Assert.IsType<UnorderedListBlock>(definition.ChildBlocks[1]);
        Assert.Equal(2, definitionListBlock.Items.Count);
        var firstDefinitionListItem = definitionListBlock.Items[0];
        var firstDefinitionListParagraph = Assert.Single(firstDefinitionListItem.ParagraphBlocks);
        var secondDefinitionListItem = definitionListBlock.Items[1];
        var secondDefinitionListParagraph = Assert.Single(secondDefinitionListItem.ParagraphBlocks);

        var table = Assert.IsType<TableBlock>(result.Document.Blocks[3]);
        var tableHeaderCell = table.HeaderCells[0];
        var tableBodyCell = table.RowCells[0][1];
        var tableCellParagraph = Assert.IsType<ParagraphBlock>(tableBodyCell.ChildBlocks[0]);
        var tableCellList = Assert.IsType<UnorderedListBlock>(tableBodyCell.ChildBlocks[1]);
        var tableCellListItem = Assert.Single(tableCellList.Items);
        var tableCellListParagraph = Assert.Single(tableCellListItem.ParagraphBlocks);

        var codeBlock = Assert.IsType<CodeBlock>(result.Document.Blocks[4]);
        var semanticFence = Assert.IsType<SemanticFencedBlock>(result.Document.Blocks[5]);
        var paragraph = Assert.IsType<ParagraphBlock>(result.Document.Blocks[6]);
        var footnote = Assert.IsType<FootnoteDefinitionBlock>(result.Document.Blocks[7]);
        var footnoteParagraph = Assert.IsType<ParagraphBlock>(Assert.Single(footnote.ChildBlocks));

        AssertSemanticObjectsHaveSourceSpans(
            heading,
            heading.Inlines,
            quote,
            quoteList,
            quoteItem,
            quoteParagraph,
            definitionList,
            definitionGroup,
            definitionTerm,
            definition,
            definitionParagraph,
            definitionListBlock,
            firstDefinitionListItem,
            firstDefinitionListParagraph,
            secondDefinitionListItem,
            secondDefinitionListParagraph,
            table,
            tableHeaderCell,
            tableBodyCell,
            tableCellParagraph,
            tableCellList,
            tableCellListItem,
            tableCellListParagraph,
            codeBlock,
            semanticFence,
            paragraph,
            footnote,
            footnoteParagraph);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Details_Body_Child_Spans() {
        var markdown = """
<details>
<summary>Summary</summary>

- item
  continued

</details>
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var details = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Details, details.Kind);
        Assert.Equal(4, details.Children.Count);

        var openingTag = details.Children[0];
        Assert.Equal(MarkdownSyntaxKind.DetailsOpeningTag, openingTag.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 9), openingTag.SourceSpan);

        var summary = details.Children[1];
        Assert.Equal(MarkdownSyntaxKind.Summary, summary.Kind);
        Assert.NotNull(summary.SourceSpan);
        Assert.Equal(2, summary.SourceSpan!.Value.StartLine);
        Assert.Equal(2, summary.SourceSpan!.Value.EndLine);

        var list = details.Children[2];
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);
        Assert.NotNull(list.SourceSpan);
        Assert.Equal(4, list.SourceSpan!.Value.StartLine);
        Assert.Equal(5, list.SourceSpan!.Value.EndLine);

        var closingTag = details.Children[3];
        Assert.Equal(MarkdownSyntaxKind.DetailsClosingTag, closingTag.Kind);
        Assert.Equal(new MarkdownSourceSpan(7, 1, 7, 10), closingTag.SourceSpan);

        var item = Assert.Single(list.Children);
        Assert.Equal(MarkdownSyntaxKind.ListItem, item.Kind);
        Assert.NotNull(item.SourceSpan);
        Assert.Equal(4, item.SourceSpan!.Value.StartLine);
        Assert.Equal(5, item.SourceSpan!.Value.EndLine);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Rebuilds_Final_Details_Syntax_After_Nested_Transform() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteNestedParagraphsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
<details>
<summary>Summary</summary>

original
</details>
""", options);

        Assert.Equal("original", result.FindDeepestNodeAtPosition(4, 2)!.Literal);

        var finalDetailsBlock = Assert.IsType<DetailsBlock>(Assert.Single(result.Document.Blocks));
        var finalDetailsParagraphBlock = Assert.IsType<ParagraphBlock>(Assert.Single(finalDetailsBlock.ChildBlocks));
        var finalDetails = Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(4, finalDetails.Children.Count);
        var finalParagraph = finalDetails.Children[2];
        var finalText = Assert.Single(finalParagraph.Children);

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalDetailsBlock, finalDetails.AssociatedObject);
        Assert.Same(finalDetailsParagraphBlock, finalParagraph.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, finalParagraph.Kind);
        Assert.Equal(new MarkdownSourceSpan(4, 1, 4, 8), finalParagraph.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(4, 1, 4, 8), Assert.IsType<ParagraphBlock>(finalParagraph.AssociatedObject).SourceSpan);
        Assert.Equal("rewritten", finalParagraph.Literal);
        Assert.Equal("rewritten", finalText.Literal);
    }

    [Fact]
    public void DetailsBlock_SyntaxChild_Owner_Interface_Rebuilds_When_Children_Change() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
<details>
<summary>Summary</summary>

original
</details>
""");

        var detailsBlock = Assert.IsType<DetailsBlock>(Assert.Single(result.Document.Blocks));
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)detailsBlock).ProvidedSyntaxChildren;
        Assert.NotNull(providedChildren);
        var oldParagraph = Assert.IsType<ParagraphBlock>(Assert.Single(detailsBlock.ChildBlocks));
        var replacement = new ParagraphBlock(new InlineSequence().Text("replacement"));

        detailsBlock.ChildBlocks.Clear();
        detailsBlock.ChildBlocks.Add(replacement);

        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)detailsBlock).BuildOwnedSyntaxChildren();
        var rebuiltSyntaxTree = OfficeIMO.Markdown.MarkdownReader.BuildSyntaxTree(result.Document);
        var rebuiltDetails = Assert.Single(rebuiltSyntaxTree.Children);
        Assert.Equal(4, rebuiltDetails.Children.Count);
        var rebuiltSummary = rebuiltDetails.Children[1];
        var rebuiltParagraph = rebuiltDetails.Children[2];

        Assert.NotSame(oldParagraph, replacement);
        Assert.NotSame(providedChildren!.Single(child => child.Kind == MarkdownSyntaxKind.Paragraph), ownedChildren[2]);
        Assert.Equal(MarkdownSyntaxKind.Summary, rebuiltSummary.Kind);
        Assert.Same(replacement, ownedChildren[2].AssociatedObject);
        Assert.Same(detailsBlock, rebuiltDetails.AssociatedObject);
        Assert.Same(replacement, rebuiltParagraph.AssociatedObject);
        Assert.Equal("replacement", rebuiltParagraph.Literal);
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(rebuiltSyntaxTree);
    }

    [Fact]
    public void DetailsBlock_SyntaxChild_Owner_Interface_Drops_Stale_Cached_Children_After_Public_Projection_Changes() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
<details>
<summary>Summary</summary>

intro

- first
</details>
""");

        var detailsBlock = Assert.IsType<DetailsBlock>(Assert.Single(result.Document.Blocks));
        var listBlock = Assert.IsType<UnorderedListBlock>(detailsBlock.ChildBlocks[1]);
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)detailsBlock).ProvidedSyntaxChildren;
        var originalListSyntax = Assert.Single(providedChildren!, child => child.Kind == MarkdownSyntaxKind.UnorderedList);

        detailsBlock.ChildBlocks.RemoveAt(0);

        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)detailsBlock).BuildOwnedSyntaxChildren();

        Assert.Equal(new[] {
            MarkdownSyntaxKind.DetailsOpeningTag,
            MarkdownSyntaxKind.Summary,
            MarkdownSyntaxKind.UnorderedList,
            MarkdownSyntaxKind.DetailsClosingTag
        }, ownedChildren.Select(child => child.Kind).ToArray());
        Assert.Same(detailsBlock.Summary, ownedChildren[1].AssociatedObject);
        Assert.Same(listBlock, ownedChildren[2].AssociatedObject);
        Assert.Equal(originalListSyntax.SourceSpan, ownedChildren[2].SourceSpan);
        Assert.DoesNotContain(ownedChildren, child => child.Kind == MarkdownSyntaxKind.Paragraph && child.Literal == "intro");
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Absolute_SourceSpans_On_Rewritten_Nested_Details_Blocks() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteNestedParagraphsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
<details>
<summary>Summary</summary>

original
</details>
""", options);

        var details = Assert.IsType<DetailsBlock>(Assert.Single(result.Document.Blocks));
        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(details.ChildBlocks));

        Assert.Equal(new MarkdownSourceSpan(4, 1, 4, 8), paragraph.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Transform_Sees_SyntaxTree_And_Nested_Block_SourceSpans() {
        var transform = new CaptureQuoteSyntaxAndBlockSpansTransform();
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(transform);

        _ = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
> original
> second
""", options);

        Assert.Equal(new MarkdownSourceSpan(1, 3, 2, 8), transform.SyntaxTreeParagraphSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 2, 8), transform.BlockParagraphSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Footnote_Paragraph_Spans() {
        var markdown = """
Lead[^1]

[^1]: first line
  continued

  second paragraph
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var footnote = Assert.Single(result.SyntaxTree.Children, node => node.Kind == MarkdownSyntaxKind.FootnoteDefinition);
        Assert.NotNull(footnote.SourceSpan);
        Assert.Equal(3, footnote.SourceSpan!.Value.StartLine);
        Assert.Equal(6, footnote.SourceSpan!.Value.EndLine);
        Assert.Equal("1", footnote.Literal);
        Assert.Equal(5, footnote.Children.Count);

        var label = footnote.Children[0];
        Assert.Equal(MarkdownSyntaxKind.FootnoteOpeningMarker, label.Kind);
        Assert.Equal("[^", label.Literal);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 2), label.SourceSpan);

        label = footnote.Children[1];
        Assert.Equal(MarkdownSyntaxKind.FootnoteLabel, label.Kind);
        Assert.Equal("1", label.Literal);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 3), label.SourceSpan);
        var semanticFootnote = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(result.Document.Blocks, block => block is FootnoteDefinitionBlock));
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 2), semanticFootnote.OpeningMarkerSourceSpan);
        Assert.Equal(label.SourceSpan, semanticFootnote.LabelSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 4, 3, 5), semanticFootnote.SeparatorMarkerSourceSpan);

        var separator = footnote.Children[2];
        Assert.Equal(MarkdownSyntaxKind.FootnoteSeparatorMarker, separator.Kind);
        Assert.Equal("]:", separator.Literal);
        Assert.Equal(new MarkdownSourceSpan(3, 4, 3, 5), separator.SourceSpan);

        var firstParagraph = footnote.Children[3];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, firstParagraph.Kind);
        Assert.NotNull(firstParagraph.SourceSpan);
        Assert.Equal(3, firstParagraph.SourceSpan!.Value.StartLine);
        Assert.Equal(4, firstParagraph.SourceSpan!.Value.EndLine);
        Assert.Equal("first line continued", firstParagraph.Literal);

        var secondParagraph = footnote.Children[4];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, secondParagraph.Kind);
        Assert.NotNull(secondParagraph.SourceSpan);
        Assert.Equal(6, secondParagraph.SourceSpan!.Value.StartLine);
        Assert.Equal(6, secondParagraph.SourceSpan!.Value.EndLine);
        Assert.Equal("second paragraph", secondParagraph.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Assigns_Absolute_SourceSpans_To_Footnote_Paragraph_ObjectModel() {
        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree("""
Lead[^1]

[^1]: first line
""");

        var footnote = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(result.Document.Blocks, block => block is FootnoteDefinitionBlock));
        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(footnote.ChildBlocks));

        Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 16), paragraph.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Footnote_Nested_Block_Spans() {
        var markdown = """
Lead[^1]

[^1]: Intro

  - first
  - second
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var footnote = Assert.Single(result.SyntaxTree.Children, node => node.Kind == MarkdownSyntaxKind.FootnoteDefinition);
        Assert.NotNull(footnote.SourceSpan);
        Assert.Equal(3, footnote.SourceSpan!.Value.StartLine);
        Assert.Equal(6, footnote.SourceSpan!.Value.EndLine);
        Assert.Equal(5, footnote.Children.Count);

        var label = footnote.Children[0];
        Assert.Equal(MarkdownSyntaxKind.FootnoteOpeningMarker, label.Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 2), label.SourceSpan);

        label = footnote.Children[1];
        Assert.Equal(MarkdownSyntaxKind.FootnoteLabel, label.Kind);
        Assert.Equal("1", label.Literal);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 3), label.SourceSpan);

        var separator = footnote.Children[2];
        Assert.Equal(MarkdownSyntaxKind.FootnoteSeparatorMarker, separator.Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 4, 3, 5), separator.SourceSpan);

        var intro = footnote.Children[3];
        Assert.Equal(MarkdownSyntaxKind.Paragraph, intro.Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 11), intro.SourceSpan);

        var list = footnote.Children[4];
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);
        Assert.Equal(new MarkdownSourceSpan(5, 3, 6, 10), list.SourceSpan);

        Assert.Equal("first", result.FindDeepestNodeAtPosition(5, 5)!.Literal);
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.FootnoteDefinition,
            MarkdownSyntaxKind.UnorderedList,
            MarkdownSyntaxKind.ListItem,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineText
        }, result.FindNodePathAtPosition(5, 5).Select(node => node.Kind).ToArray());
    }

    [Fact]
    public void ParseWithSyntaxTree_Assigns_SourceSpan_To_FootnoteDefinition_ObjectModel() {
        var markdown = """
Lead[^1]

[^1]: first line
  continued

  second paragraph
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var footnote = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(result.Document.Blocks, block => block is FootnoteDefinitionBlock));
        Assert.Equal(new MarkdownSourceSpan(3, 1, 6, 18), footnote.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Preserves_Indented_Footnote_Label_SourceSpan() {
        var markdown = """
Lead[^note]

  [^note]: first line
    continued
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics(markdown);

        var footnote = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(result.Document.Blocks, block => block is FootnoteDefinitionBlock));
        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 4), footnote.OpeningMarkerSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 5, 3, 8), footnote.LabelSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 10), footnote.SeparatorMarkerSourceSpan);

        var syntaxFootnote = Assert.Single(result.SyntaxTree.Children, node => node.Kind == MarkdownSyntaxKind.FootnoteDefinition);
        var syntaxOpeningMarker = Assert.Single(syntaxFootnote.Children, child => child.Kind == MarkdownSyntaxKind.FootnoteOpeningMarker);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 4), syntaxOpeningMarker.SourceSpan);
        var syntaxLabel = Assert.Single(syntaxFootnote.Children, child => child.Kind == MarkdownSyntaxKind.FootnoteLabel);
        Assert.Equal(new MarkdownSourceSpan(3, 5, 3, 8), syntaxLabel.SourceSpan);
        var syntaxSeparator = Assert.Single(syntaxFootnote.Children, child => child.Kind == MarkdownSyntaxKind.FootnoteSeparatorMarker);
        Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 10), syntaxSeparator.SourceSpan);

        var finalFootnote = Assert.Single(result.FinalSyntaxTree.Children, node => node.Kind == MarkdownSyntaxKind.FootnoteDefinition);
        var finalOpeningMarker = Assert.Single(finalFootnote.Children, child => child.Kind == MarkdownSyntaxKind.FootnoteOpeningMarker);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 4), finalOpeningMarker.SourceSpan);
        var finalLabel = Assert.Single(finalFootnote.Children, child => child.Kind == MarkdownSyntaxKind.FootnoteLabel);
        Assert.Equal(new MarkdownSourceSpan(3, 5, 3, 8), finalLabel.SourceSpan);
        var finalSeparator = Assert.Single(finalFootnote.Children, child => child.Kind == MarkdownSyntaxKind.FootnoteSeparatorMarker);
        Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 10), finalSeparator.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Rebuilds_Final_Footnote_Syntax_After_Nested_Transform() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteNestedParagraphsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
Lead[^1]

[^1]: original
""", options);

        var finalFootnoteBlock = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(result.Document.Blocks, block => block is FootnoteDefinitionBlock));
        var finalFootnoteParagraphBlock = Assert.IsType<ParagraphBlock>(Assert.Single(finalFootnoteBlock.ChildBlocks));
        var finalFootnote = Assert.Single(result.FinalSyntaxTree.Children, node => node.Kind == MarkdownSyntaxKind.FootnoteDefinition);
        Assert.Equal(4, finalFootnote.Children.Count);
        var finalOpeningMarker = finalFootnote.Children[0];
        Assert.Equal(MarkdownSyntaxKind.FootnoteOpeningMarker, finalOpeningMarker.Kind);
        Assert.Equal("[^", finalOpeningMarker.Literal);
        var finalLabel = finalFootnote.Children[1];
        Assert.Equal(MarkdownSyntaxKind.FootnoteLabel, finalLabel.Kind);
        Assert.Equal("1", finalLabel.Literal);
        var finalSeparator = finalFootnote.Children[2];
        Assert.Equal(MarkdownSyntaxKind.FootnoteSeparatorMarker, finalSeparator.Kind);
        Assert.Equal("]:", finalSeparator.Literal);
        var finalParagraph = finalFootnote.Children[3];
        var finalText = Assert.Single(finalParagraph.Children);

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalFootnoteBlock, finalFootnote.AssociatedObject);
        Assert.Same(finalFootnoteParagraphBlock, finalParagraph.AssociatedObject);
        Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 14), finalParagraph.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 14), Assert.IsType<ParagraphBlock>(finalParagraph.AssociatedObject).SourceSpan);
        Assert.Equal("rewritten", finalParagraph.Literal);
        Assert.Equal("rewritten", finalText.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Absolute_SourceSpans_On_Rewritten_Nested_Footnote_Blocks() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new RewriteNestedParagraphsTransform("rewritten"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
Lead[^1]

[^1]: original
""", options);

        var footnote = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(result.Document.Blocks, block => block is FootnoteDefinitionBlock));
        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(footnote.ChildBlocks));

        Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 14), paragraph.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Aggregate_SourceSpans_On_Merged_Nested_Quote_Blocks() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new MergeFirstTwoParagraphsInNestedBlockListsTransform("merged"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
> alpha
>
> beta
""", options);

        var quote = Assert.IsType<QuoteBlock>(Assert.Single(result.Document.Blocks));
        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(quote.ChildBlocks));
        Assert.Equal(new MarkdownSourceSpan(1, 3, 3, 6), paragraph.SourceSpan);

        var finalQuote = Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(3, finalQuote.Children.Count(child => child.Kind == MarkdownSyntaxKind.QuoteMarker));
        var finalParagraph = Assert.Single(finalQuote.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph);
        var finalText = Assert.Single(finalParagraph.Children);

        Assert.Equal(new MarkdownSourceSpan(1, 3, 3, 6), finalParagraph.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 3, 6), Assert.IsType<ParagraphBlock>(finalParagraph.AssociatedObject).SourceSpan);
        Assert.Equal("merged", finalParagraph.Literal);
        Assert.Equal("merged", finalText.Literal);
        Assert.Null(finalText.SourceSpan);

        var diagnostic = Assert.Single(result.TransformDiagnostics);
        Assert.Equal("Document > Quote", diagnostic.AffectedOriginalBlockPath);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 6), diagnostic.AffectedOriginalBlockSpan);
        Assert.Equal("Document > Quote", diagnostic.AffectedFinalBlockPath);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 6), diagnostic.AffectedFinalBlockSpan);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Final_Quote_List_Syntax_Associations_For_MultiParagraph_List_Items() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new MergeFirstTwoParagraphsInNestedBlockListsTransform("merged"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
> - alpha
>
>   beta
""", options);

        var finalQuoteBlock = Assert.IsType<QuoteBlock>(Assert.Single(result.Document.Blocks));
        var finalListBlock = Assert.IsType<UnorderedListBlock>(Assert.Single(finalQuoteBlock.ChildBlocks));
        var finalListItemBlock = Assert.IsType<ListItem>(Assert.Single(finalListBlock.Items));
        var finalParagraphBlocks = finalListItemBlock.ParagraphBlocks.ToArray();

        var finalQuote = Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(3, finalQuote.Children.Count(child => child.Kind == MarkdownSyntaxKind.QuoteMarker));
        var finalList = Assert.Single(finalQuote.Children, child => child.Kind == MarkdownSyntaxKind.UnorderedList);
        var finalListItem = Assert.Single(finalList.Children);
        var finalParagraphs = finalListItem.Children.Where(child => child.Kind == MarkdownSyntaxKind.Paragraph).ToArray();

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalQuoteBlock, finalQuote.AssociatedObject);
        Assert.Same(finalListBlock, finalList.AssociatedObject);
        Assert.Same(finalListItemBlock, finalListItem.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, finalListItem.Children[0].Kind);
        Assert.Equal(2, finalParagraphBlocks.Length);
        Assert.Equal(2, finalParagraphs.Length);
        Assert.Same(finalParagraphBlocks[0], finalParagraphs[0].AssociatedObject);
        Assert.Same(finalParagraphBlocks[1], finalParagraphs[1].AssociatedObject);
        Assert.Equal("alpha", finalParagraphs[0].Literal);
        Assert.Equal("beta", finalParagraphs[1].Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Final_Callout_List_Syntax_Associations_For_MultiParagraph_List_Items() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new MergeFirstTwoParagraphsInNestedBlockListsTransform("merged"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
> [!NOTE] Title
> - alpha
>
>   beta
""", options);

        var finalCalloutBlock = Assert.IsType<CalloutBlock>(Assert.Single(result.Document.Blocks));
        var finalListBlock = Assert.IsType<UnorderedListBlock>(Assert.Single(finalCalloutBlock.ChildBlocks));
        var finalListItemBlock = Assert.IsType<ListItem>(Assert.Single(finalListBlock.Items));
        var finalParagraphBlocks = finalListItemBlock.ParagraphBlocks.ToArray();

        var finalCallout = Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(5, finalCallout.Children.Count);
        var finalTitle = finalCallout.Children[3];
        var finalList = finalCallout.Children[4];
        var finalListItem = Assert.Single(finalList.Children);
        var finalParagraphs = finalListItem.Children.Where(child => child.Kind == MarkdownSyntaxKind.Paragraph).ToArray();

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalCalloutBlock, finalCallout.AssociatedObject);
        Assert.Same(finalCalloutBlock.TitleInlines, finalTitle.AssociatedObject);
        Assert.Same(finalListBlock, finalList.AssociatedObject);
        Assert.Same(finalListItemBlock, finalListItem.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, finalListItem.Children[0].Kind);
        Assert.Equal(2, finalParagraphBlocks.Length);
        Assert.Equal(2, finalParagraphs.Length);
        Assert.Same(finalParagraphBlocks[0], finalParagraphs[0].AssociatedObject);
        Assert.Same(finalParagraphBlocks[1], finalParagraphs[1].AssociatedObject);
        Assert.Equal("alpha", finalParagraphs[0].Literal);
        Assert.Equal("beta", finalParagraphs[1].Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Final_Details_List_Syntax_Associations_For_MultiParagraph_List_Items() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new MergeFirstTwoParagraphsInNestedBlockListsTransform("merged"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
<details>
<summary>Summary</summary>

- alpha

  beta
</details>
""", options);

        var finalDetailsBlock = Assert.IsType<DetailsBlock>(Assert.Single(result.Document.Blocks));
        var finalListBlock = Assert.IsType<UnorderedListBlock>(Assert.Single(finalDetailsBlock.ChildBlocks));
        var finalListItemBlock = Assert.IsType<ListItem>(Assert.Single(finalListBlock.Items));
        var finalParagraphBlocks = finalListItemBlock.ParagraphBlocks.ToArray();

        var finalDetails = Assert.Single(result.FinalSyntaxTree.Children);
        Assert.Equal(4, finalDetails.Children.Count);
        var finalList = finalDetails.Children[2];
        var finalListItem = Assert.Single(finalList.Children);
        var finalParagraphs = finalListItem.Children.Where(child => child.Kind == MarkdownSyntaxKind.Paragraph).ToArray();

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalDetailsBlock, finalDetails.AssociatedObject);
        Assert.Same(finalListBlock, finalList.AssociatedObject);
        Assert.Same(finalListItemBlock, finalListItem.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, finalListItem.Children[0].Kind);
        Assert.Equal(2, finalParagraphBlocks.Length);
        Assert.Equal(2, finalParagraphs.Length);
        Assert.Same(finalParagraphBlocks[0], finalParagraphs[0].AssociatedObject);
        Assert.Same(finalParagraphBlocks[1], finalParagraphs[1].AssociatedObject);
        Assert.Equal("alpha", finalParagraphs[0].Literal);
        Assert.Equal("beta", finalParagraphs[1].Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Final_Footnote_List_Syntax_Associations_For_MultiParagraph_List_Items() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new MergeFirstTwoParagraphsInNestedBlockListsTransform("merged"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
Lead[^1]

[^1]:
  - alpha

    beta
""", options);

        var finalFootnoteBlock = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(result.Document.Blocks, block => block is FootnoteDefinitionBlock));
        var finalListBlock = Assert.IsType<UnorderedListBlock>(Assert.Single(finalFootnoteBlock.ChildBlocks));
        var finalListItemBlock = Assert.IsType<ListItem>(Assert.Single(finalListBlock.Items));
        var finalParagraphBlocks = finalListItemBlock.ParagraphBlocks.ToArray();

        var finalFootnote = Assert.Single(result.FinalSyntaxTree.Children, node => node.Kind == MarkdownSyntaxKind.FootnoteDefinition);
        Assert.Equal(4, finalFootnote.Children.Count);
        Assert.Equal(MarkdownSyntaxKind.FootnoteOpeningMarker, finalFootnote.Children[0].Kind);
        Assert.Equal(MarkdownSyntaxKind.FootnoteLabel, finalFootnote.Children[1].Kind);
        Assert.Equal(MarkdownSyntaxKind.FootnoteSeparatorMarker, finalFootnote.Children[2].Kind);
        var finalList = finalFootnote.Children[3];
        var finalListItem = Assert.Single(finalList.Children);
        var finalParagraphs = finalListItem.Children.Where(child => child.Kind == MarkdownSyntaxKind.Paragraph).ToArray();

        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(finalFootnoteBlock, finalFootnote.AssociatedObject);
        Assert.Same(finalListBlock, finalList.AssociatedObject);
        Assert.Same(finalListItemBlock, finalListItem.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, finalListItem.Children[0].Kind);
        Assert.Equal(2, finalParagraphBlocks.Length);
        Assert.Equal(2, finalParagraphs.Length);
        Assert.Same(finalParagraphBlocks[0], finalParagraphs[0].AssociatedObject);
        Assert.Same(finalParagraphBlocks[1], finalParagraphs[1].AssociatedObject);
        Assert.Equal("alpha", finalParagraphs[0].Literal);
        Assert.Equal("beta", finalParagraphs[1].Literal);
    }

    [Fact]
    public void ParseWithSyntaxTreeAndDiagnostics_Preserves_Aggregate_SourceSpans_On_Split_Nested_Footnote_Blocks() {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new SplitFirstParagraphInNestedBlockListsTransform("first", "second"));

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTreeAndDiagnostics("""
Lead[^1]

[^1]: alpha beta
""", options);

        var footnote = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(result.Document.Blocks, block => block is FootnoteDefinitionBlock));
        Assert.Equal(2, footnote.ChildBlocks.Count);
        Assert.All(footnote.ChildBlocks, block => Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 16), Assert.IsType<ParagraphBlock>(block).SourceSpan));

        var finalFootnote = Assert.Single(result.FinalSyntaxTree.Children, node => node.Kind == MarkdownSyntaxKind.FootnoteDefinition);
        Assert.Equal(5, finalFootnote.Children.Count);
        Assert.Equal(MarkdownSyntaxKind.FootnoteOpeningMarker, finalFootnote.Children[0].Kind);
        Assert.Equal(MarkdownSyntaxKind.FootnoteLabel, finalFootnote.Children[1].Kind);
        Assert.Equal(MarkdownSyntaxKind.FootnoteSeparatorMarker, finalFootnote.Children[2].Kind);
        var finalParagraphs = finalFootnote.Children.Skip(3).ToArray();
        Assert.Equal(2, finalParagraphs.Length);
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
        Assert.Same(footnote, finalFootnote.AssociatedObject);
        Assert.Same(footnote.ChildBlocks[0], finalParagraphs[0].AssociatedObject);
        Assert.Same(footnote.ChildBlocks[1], finalParagraphs[1].AssociatedObject);
        Assert.All(finalParagraphs, paragraph => Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 16), paragraph.SourceSpan));
        Assert.All(finalParagraphs, paragraph => Assert.Equal(new MarkdownSourceSpan(3, 7, 3, 16), Assert.IsType<ParagraphBlock>(paragraph.AssociatedObject).SourceSpan));
        Assert.Equal("first", finalParagraphs[0].Literal);
        Assert.Equal("second", finalParagraphs[1].Literal);
        Assert.All(finalParagraphs.Select(paragraph => Assert.Single(paragraph.Children)), textNode => Assert.Null(textNode.SourceSpan));
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Table_Row_Spans() {
        var markdown = """
| Name | Value |
| --- | ---: |
| One | 1 |
| Two | 2 |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var table = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Table, table.Kind);
        Assert.NotNull(table.SourceSpan);
        Assert.Equal(1, table.SourceSpan!.Value.StartLine);
        Assert.Equal(4, table.SourceSpan!.Value.EndLine);
        Assert.Equal(4, table.Children.Count);

        var header = table.Children[0];
        Assert.Equal(MarkdownSyntaxKind.TableHeader, header.Kind);
        Assert.NotNull(header.SourceSpan);
        Assert.Equal(1, header.SourceSpan!.Value.StartLine);
        Assert.Equal(1, header.SourceSpan!.Value.EndLine);
        Assert.Equal("Name | Value", header.Literal);

        var alignment = table.Children[1];
        Assert.Equal(MarkdownSyntaxKind.TableAlignmentRow, alignment.Kind);
        Assert.NotNull(alignment.SourceSpan);
        Assert.Equal(2, alignment.SourceSpan!.Value.StartLine);
        Assert.Equal(2, alignment.SourceSpan!.Value.EndLine);
        Assert.Equal("--- | ---:", alignment.Literal);

        var firstRow = table.Children[2];
        Assert.Equal(MarkdownSyntaxKind.TableRow, firstRow.Kind);
        Assert.NotNull(firstRow.SourceSpan);
        Assert.Equal(3, firstRow.SourceSpan!.Value.StartLine);
        Assert.Equal(3, firstRow.SourceSpan!.Value.EndLine);
        Assert.Equal("One | 1", firstRow.Literal);

        var secondRow = table.Children[3];
        Assert.Equal(MarkdownSyntaxKind.TableRow, secondRow.Kind);
        Assert.NotNull(secondRow.SourceSpan);
        Assert.Equal(4, secondRow.SourceSpan!.Value.StartLine);
        Assert.Equal(4, secondRow.SourceSpan!.Value.EndLine);
        Assert.Equal("Two | 2", secondRow.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Associates_Table_Row_Syntax_With_Row_Ast_Objects() {
        var markdown = """
| Name | Value |
| --- | ---: |
| One | 1 |
| Two | 2 |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var tableBlock = Assert.IsType<TableBlock>(Assert.Single(result.Document.Blocks));
        var tableSyntax = Assert.Single(result.SyntaxTree.Children);
        var finalTableSyntax = Assert.Single(result.FinalSyntaxTree.Children);

        var headerRow = tableBlock.HeaderRow;
        Assert.NotNull(headerRow);
        var bodyRows = tableBlock.BodyRows;
        Assert.Equal(2, bodyRows.Count);

        Assert.Same(headerRow, tableSyntax.Children[0].AssociatedObject);
        Assert.Same(bodyRows[0], tableSyntax.Children[2].AssociatedObject);
        Assert.Same(bodyRows[1], tableSyntax.Children[3].AssociatedObject);
        Assert.Same(headerRow, finalTableSyntax.Children[0].AssociatedObject);
        Assert.Same(bodyRows[0], finalTableSyntax.Children[2].AssociatedObject);
        Assert.Same(bodyRows[1], finalTableSyntax.Children[3].AssociatedObject);

        Assert.True(headerRow!.IsHeader);
        Assert.Equal(-1, headerRow.RowIndex);
        Assert.Equal(2, headerRow.Cells.Count);
        Assert.False(bodyRows[0].IsHeader);
        Assert.Equal(0, bodyRows[0].RowIndex);
        Assert.Equal(2, bodyRows[0].Cells.Count);
        Assert.Same(tableBlock, headerRow.Parent);
        Assert.Same(tableBlock, bodyRows[0].Parent);
        Assert.Same(headerRow, tableBlock.GetHeaderCell(0)!.Parent);
        Assert.Same(bodyRows[0], tableBlock.GetCell(0, 0)!.Parent);

        Assert.Equal(tableSyntax.Children[0].SourceSpan, headerRow.SourceSpan);
        Assert.Equal(tableSyntax.Children[2].SourceSpan, bodyRows[0].SourceSpan);
        Assert.Equal(headerRow, result.FindFinalAssociatedObjectContainingSpan<TableRow>(headerRow.SourceSpan!.Value));
        Assert.Equal(bodyRows[0], result.FindFinalAssociatedObjectContainingSpan<TableRow>(bodyRows[0].SourceSpan!.Value));

        Assert.Equal(new[] { -1, 0, 1 }, result.Document.DescendantTableRows().Select(row => row.RowIndex).ToArray());
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Table_Cell_Nodes_And_Cell_Block_Content() {
        var markdown = """
| Name | Notes |
| --- | --- |
| One | Intro<br><br>- first<br>- second |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var table = Assert.Single(result.SyntaxTree.Children);
        var header = table.Children[0];
        Assert.Equal(2, header.Children.Count);
        Assert.All(header.Children, cell => Assert.Equal(MarkdownSyntaxKind.TableCell, cell.Kind));
        Assert.Equal("Name", header.Children[0].Literal);
        Assert.Equal("Notes", header.Children[1].Literal);

        var row = table.Children[2];
        Assert.Equal(2, row.Children.Count);
        Assert.All(row.Children, cell => Assert.Equal(MarkdownSyntaxKind.TableCell, cell.Kind));
        Assert.Equal("One", row.Children[0].Literal);
        Assert.Equal("Intro<br><br>- first<br>- second", row.Children[1].Literal);

        var noteBlocks = row.Children[1].Children;
        Assert.Equal(2, noteBlocks.Count);
        Assert.Equal(MarkdownSyntaxKind.Paragraph, noteBlocks[0].Kind);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, noteBlocks[1].Kind);
        Assert.All(noteBlocks, block => Assert.Equal(3, block.SourceSpan!.Value.StartLine));
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Table_Cell_SourceSpans_And_Position_Lookups() {
        var markdown = """
| Name | Notes |
| --- | --- |
| One | Intro<br><br>- first<br>- second |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var table = Assert.Single(result.SyntaxTree.Children);
        var row = table.Children[2];
        var valueCell = row.Children[1];

        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 5), row.Children[0].SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 40), valueCell.SourceSpan);

        var intro = valueCell.Children[0];
        Assert.Equal(new MarkdownSourceSpan(3, 9, 3, 13), intro.SourceSpan);

        var list = valueCell.Children[1];
        Assert.Equal(new MarkdownSourceSpan(3, 22, 3, 40), list.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 22, 3, 28), list.Children[0].SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, list.Children[0].Children[0].Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 33, 3, 40), list.Children[1].SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.ListMarker, list.Children[1].Children[0].Kind);

        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(3, 3)!.Kind);
        Assert.Equal("One", result.FindDeepestNodeAtPosition(3, 3)!.Literal);
        Assert.Equal("Intro", result.FindDeepestNodeAtPosition(3, 10)!.Literal);
        Assert.Equal("first", result.FindDeepestNodeAtPosition(3, 24)!.Literal);
        Assert.Equal("second", result.FindDeepestNodeAtPosition(3, 36)!.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Empty_Table_Cell_SourceSpans_And_Semantic_Owners() {
        var markdown = """
| Name |  |
| --- | --- |
| One |  |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var tableBlock = Assert.IsType<TableBlock>(Assert.Single(result.Document.Blocks));
        var tableSyntax = Assert.Single(result.SyntaxTree.Children);

        var headerEmptySyntax = tableSyntax.Children[0].Children[1];
        var bodyEmptySyntax = tableSyntax.Children[2].Children[1];
        var headerEmptyCell = tableBlock.GetHeaderCell(1);
        var bodyEmptyCell = tableBlock.GetCell(0, 1);

        Assert.NotNull(headerEmptyCell);
        Assert.NotNull(bodyEmptyCell);
        Assert.Same(headerEmptyCell, headerEmptySyntax.AssociatedObject);
        Assert.Same(bodyEmptyCell, bodyEmptySyntax.AssociatedObject);
        Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 10), headerEmptySyntax.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 10), headerEmptyCell!.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 8, 3, 9), bodyEmptySyntax.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 8, 3, 9), bodyEmptyCell!.SourceSpan);

        Assert.Equal(MarkdownSyntaxKind.TableCell, result.FindDeepestNodeAtPosition(3, 8)!.Kind);
    }

    [Fact]
    public void Table_Cells_Expose_Row_Column_Metadata_And_Targeted_Accessors() {
        var markdown = """
| Name | Value |
| --- | --- |
| One | 1 |
| Two | 2 |
""";

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(document.Blocks));

        var header = table.GetHeaderCell(1);
        Assert.NotNull(header);
        Assert.True(header!.IsHeader);
        Assert.Equal(-1, header.RowIndex);
        Assert.Equal(1, header.ColumnIndex);

        var body = table.GetCell(1, 0);
        Assert.NotNull(body);
        Assert.False(body!.IsHeader);
        Assert.Equal(1, body.RowIndex);
        Assert.Equal(0, body.ColumnIndex);

        var cells = table.EnumerateCells().ToArray();
        Assert.Equal(6, cells.Length);
        Assert.Equal(new[] { -1, -1, 0, 0, 1, 1 }, cells.Select(cell => cell.RowIndex).ToArray());
        Assert.Equal(new[] { 0, 1, 0, 1, 0, 1 }, cells.Select(cell => cell.ColumnIndex).ToArray());
    }

    [Fact]
    public void Table_Block_Public_ChildBlocks_Expose_Cell_Block_Projection() {
        var markdown = """
| Name | Value |
| --- | --- |
| One | 1 |
""";

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(document.Blocks));

        var nameHeader = table.GetHeaderCell(0);
        var valueHeader = table.GetHeaderCell(1);
        var nameBody = table.GetCell(0, 0);
        var valueBody = table.GetCell(0, 1);
        Assert.NotNull(nameHeader);
        Assert.NotNull(valueHeader);
        Assert.NotNull(nameBody);
        Assert.NotNull(valueBody);
        var childBlocks = table.ChildBlocks;

        Assert.Equal(4, childBlocks.Count);
        Assert.Same(Assert.Single(nameHeader!.ChildBlocks), childBlocks[0]);
        Assert.Same(Assert.Single(valueHeader!.ChildBlocks), childBlocks[1]);
        Assert.Same(Assert.Single(nameBody!.ChildBlocks), childBlocks[2]);
        Assert.Same(Assert.Single(valueBody!.ChildBlocks), childBlocks[3]);
        Assert.Equal(childBlocks, ((IChildMarkdownBlockContainer)table).ChildBlocks);
    }

    [Fact]
    public void TableBlock_SyntaxChild_Owner_Interface_Uses_Row_Syntax_While_ChildBlocks_Stay_Cell_Blocks() {
        const string markdown = """
| Name | Notes |
| --- | --- |
| One | Intro<br><br>- first<br>- second |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(result.Document.Blocks));
        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)table).BuildOwnedSyntaxChildren();
        var finalTable = Assert.Single(result.FinalSyntaxTree.Children);
        var childBlocks = ((IChildMarkdownBlockContainer)table).ChildBlocks;

        Assert.Null(((ISyntaxChildrenMarkdownBlock)table).ProvidedSyntaxChildren);
        Assert.Equal(
            new[] { MarkdownSyntaxKind.TableHeader, MarkdownSyntaxKind.TableAlignmentRow, MarkdownSyntaxKind.TableRow },
            ownedChildren.Select(child => child.Kind).ToArray());
        Assert.Equal(ownedChildren.Select(child => child.Kind), finalTable.Children.Select(child => child.Kind));

        var bodyRow = ownedChildren[2];
        var notesCellSyntax = bodyRow.Children[1];
        var notesCell = table.GetCell(0, 1);
        Assert.NotNull(notesCell);
        Assert.Same(notesCell, notesCellSyntax.AssociatedObject);
        Assert.Equal(new[] { MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.UnorderedList }, notesCellSyntax.Children.Select(child => child.Kind).ToArray());
        Assert.Equal(5, childBlocks.Count);
        Assert.Same(Assert.Single(table.GetHeaderCell(0)!.ChildBlocks), childBlocks[0]);
        Assert.Same(Assert.Single(table.GetHeaderCell(1)!.ChildBlocks), childBlocks[1]);
        Assert.Same(Assert.Single(table.GetCell(0, 0)!.ChildBlocks), childBlocks[2]);
        Assert.Same(notesCell!.ChildBlocks[0], childBlocks[3]);
        Assert.Same(notesCell.ChildBlocks[1], childBlocks[4]);
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
    }

    [Fact]
    public void TableCell_ChildContainer_Interface_Uses_Cell_Blocks() {
        var markdown = """
| Name | Value |
| --- | --- |
| One | 1 |
""";

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(document.Blocks));
        var cell = table.GetCell(0, 0);

        Assert.NotNull(cell);
        var block = Assert.Single(cell!.ChildBlocks);
        Assert.Equal(cell.ChildBlocks, ((IChildMarkdownBlockContainer)cell).ChildBlocks);
    }

    [Fact]
    public void TableCell_SyntaxChild_Owner_Interface_Uses_Parsed_Cell_SyntaxChildren() {
        const string markdown = """
| Section | Notes |
| --- | --- |
| Alpha | Intro<br><br>- first<br>- second |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(result.Document.Blocks));
        var cell = table.GetCell(0, 1);

        Assert.NotNull(cell);
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)cell!).ProvidedSyntaxChildren;
        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)cell).BuildOwnedSyntaxChildren();
        var finalCell = result.FinalSyntaxTree.Children[0].Children[2].Children[1];

        Assert.NotNull(providedChildren);
        Assert.Equal(new[] { MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.UnorderedList }, providedChildren!.Select(child => child.Kind).ToArray());
        Assert.Equal(providedChildren.Count, ownedChildren.Count);
        Assert.NotSame(providedChildren[0], ownedChildren[0]);
        Assert.NotSame(providedChildren[1], ownedChildren[1]);
        Assert.Equal(providedChildren[0].SourceSpan, ownedChildren[0].SourceSpan);
        Assert.Equal(providedChildren[1].SourceSpan, ownedChildren[1].SourceSpan);
        Assert.Same(cell.ChildBlocks[0], ownedChildren[0].AssociatedObject);
        Assert.Same(cell.ChildBlocks[1], ownedChildren[1].AssociatedObject);
        Assert.Equal(ownedChildren.Select(child => child.Kind), finalCell.Children.Select(child => child.Kind));
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(result);
    }

    [Fact]
    public void TableCell_SyntaxChild_Owner_Interface_Rebuilds_When_Cell_Blocks_Change() {
        const string markdown = """
| Section | Notes |
| --- | --- |
| Alpha | Original<br><br>- first |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(result.Document.Blocks));
        var cell = table.GetCell(0, 1);

        Assert.NotNull(cell);
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)cell!).ProvidedSyntaxChildren;
        Assert.NotNull(providedChildren);
        var oldParagraph = Assert.IsType<ParagraphBlock>(cell.ChildBlocks[0]);
        var replacement = new ParagraphBlock(new InlineSequence().Text("Replacement"));

        cell.ChildBlocks.Clear();
        cell.ChildBlocks.Add(replacement);

        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)cell).BuildOwnedSyntaxChildren();
        var rebuiltSyntaxTree = OfficeIMO.Markdown.MarkdownReader.BuildSyntaxTree(result.Document);
        var rebuiltCell = rebuiltSyntaxTree.Children[0].Children[2].Children[1];
        var rebuiltParagraph = Assert.Single(rebuiltCell.Children);

        Assert.NotSame(oldParagraph, replacement);
        Assert.NotSame(providedChildren![0], ownedChildren[0]);
        Assert.Same(replacement, Assert.Single(ownedChildren).AssociatedObject);
        Assert.Same(cell, rebuiltCell.AssociatedObject);
        Assert.Same(replacement, rebuiltParagraph.AssociatedObject);
        Assert.Equal("Replacement", rebuiltParagraph.Literal);
        MarkdownInvariantAssert.SyntaxTreeIsWellFormed(rebuiltSyntaxTree);
    }

    [Fact]
    public void TableCell_SyntaxChild_Owner_Interface_Drops_Stale_Cached_Children_After_Public_Projection_Changes() {
        const string markdown = """
| Section | Notes |
| --- | --- |
| Alpha | Intro<br><br>- first |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(result.Document.Blocks));
        var cell = table.GetCell(0, 1);

        Assert.NotNull(cell);
        var listBlock = Assert.IsType<UnorderedListBlock>(cell!.ChildBlocks[1]);
        var providedChildren = ((ISyntaxChildrenMarkdownBlock)cell).ProvidedSyntaxChildren;
        var originalListSyntax = Assert.Single(providedChildren!, child => child.Kind == MarkdownSyntaxKind.UnorderedList);

        cell.ChildBlocks.RemoveAt(0);

        var ownedChildren = ((IOwnedSyntaxChildrenMarkdownBlock)cell).BuildOwnedSyntaxChildren();

        Assert.Equal(new[] { MarkdownSyntaxKind.UnorderedList }, ownedChildren.Select(child => child.Kind).ToArray());
        Assert.Same(listBlock, ownedChildren[0].AssociatedObject);
        Assert.Equal(originalListSyntax.SourceSpan, ownedChildren[0].SourceSpan);
        Assert.DoesNotContain(ownedChildren, child => child.Kind == MarkdownSyntaxKind.Paragraph && child.Literal == "Intro");
    }

    [Fact]
    public void Document_Can_Enumerate_Descendant_Tables_And_Table_Cells() {
        var markdown = """
> | Name | Value |
> | --- | --- |
> | One | 1 |
""";

        var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);

        var table = Assert.Single(document.DescendantTables());
        Assert.Single(document.DescendantsAndSelf().OfType<QuoteBlock>());

        var cells = document.DescendantTableCells().ToArray();
        Assert.Equal(4, cells.Length);
        Assert.True(cells[0].IsHeader);
        Assert.Equal(-1, cells[0].RowIndex);
        Assert.Equal(0, cells[0].ColumnIndex);
        Assert.False(cells[2].IsHeader);
        Assert.Equal(0, cells[2].RowIndex);
        Assert.Equal(0, cells[2].ColumnIndex);
        var targetedCell = table.GetCell(0, 1);
        Assert.NotNull(targetedCell);
        Assert.Equal(cells[3].Markdown, targetedCell!.Markdown);
        Assert.Equal(cells[3].RowIndex, targetedCell.RowIndex);
        Assert.Equal(cells[3].ColumnIndex, targetedCell.ColumnIndex);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Headerless_Table_Row_Spans() {
        var markdown = """
| One | 1 |
| Two | 2 |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var table = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Table, table.Kind);
        Assert.Equal(2, table.Children.Count);

        var firstRow = table.Children[0];
        Assert.Equal(MarkdownSyntaxKind.TableRow, firstRow.Kind);
        Assert.NotNull(firstRow.SourceSpan);
        Assert.Equal(1, firstRow.SourceSpan!.Value.StartLine);
        Assert.Equal("One | 1", firstRow.Literal);

        var secondRow = table.Children[1];
        Assert.Equal(MarkdownSyntaxKind.TableRow, secondRow.Kind);
        Assert.NotNull(secondRow.SourceSpan);
        Assert.Equal(2, secondRow.SourceSpan!.Value.StartLine);
        Assert.Equal("Two | 2", secondRow.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Fenced_Code_Block_Structure() {
        var markdown = """
```csharp
Console.WriteLine("hi");
```
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var code = Assert.Single(result.SyntaxTree.Children);
        var codeBlock = Assert.IsType<CodeBlock>(code.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.CodeBlock, code.Kind);
        Assert.NotNull(code.SourceSpan);
        Assert.Equal(1, code.SourceSpan!.Value.StartLine);
        Assert.Equal(3, code.SourceSpan!.Value.EndLine);
        Assert.Equal(4, code.Children.Count);

        var opening = code.Children[0];
        Assert.Equal(MarkdownSyntaxKind.CodeFenceOpening, opening.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 3), opening.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 3), codeBlock.OpeningFenceSourceSpan);
        Assert.Equal("```", opening.Literal);

        var info = code.Children[1];
        Assert.Equal(MarkdownSyntaxKind.CodeFenceInfo, info.Kind);
        Assert.NotNull(info.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 9), info.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 9), codeBlock.InfoStringSourceSpan);
        Assert.Equal("csharp", info.Literal);

        var content = code.Children[2];
        Assert.Equal(MarkdownSyntaxKind.CodeContent, content.Kind);
        Assert.NotNull(content.SourceSpan);
        Assert.Equal(2, content.SourceSpan!.Value.StartLine);
        Assert.Equal(2, content.SourceSpan!.Value.EndLine);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 24), codeBlock.ContentSourceSpan);
        Assert.Equal("Console.WriteLine(\"hi\");", content.Literal);

        var closing = code.Children[3];
        Assert.Equal(MarkdownSyntaxKind.CodeFenceClosing, closing.Kind);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), closing.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), codeBlock.ClosingFenceSourceSpan);
        Assert.Equal("```", closing.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Maps_Closing_Fence_After_BlankOnly_Fenced_Content() {
        var markdown = "```csharp\n\n```\n";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var code = Assert.Single(result.SyntaxTree.Children);
        var codeBlock = Assert.IsType<CodeBlock>(code.AssociatedObject);
        var content = Assert.Single(code.Children, child => child.Kind == MarkdownSyntaxKind.CodeContent);
        var closing = Assert.Single(code.Children, child => child.Kind == MarkdownSyntaxKind.CodeFenceClosing);

        Assert.Equal(string.Empty, codeBlock.Content);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 1), content.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 1), codeBlock.ContentSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), closing.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), codeBlock.ClosingFenceSourceSpan);
        Assert.Equal(MarkdownSyntaxKind.CodeFenceClosing, result.FindDeepestNodeAtPosition(3, 2)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Maps_CustomContainer_Fences_Info_And_Children() {
        var markdown = """
::: note
hello
:::
""";
        var options = MarkdownLoadOptions.CreatePortableProfile();
        options.CustomContainers = true;

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);

        var container = Assert.Single(result.SyntaxTree.Children);
        var block = Assert.IsType<CustomContainerBlock>(container.AssociatedObject);
        Assert.Equal(MarkdownSyntaxKind.CustomContainer, container.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 3), container.SourceSpan);
        Assert.Equal("note", block.Name);
        Assert.Equal("note", block.Info);

        var opening = Assert.Single(container.Children, node => node.Kind == MarkdownSyntaxKind.CustomContainerOpeningFence);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 3), opening.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 3), block.OpeningFenceSourceSpan);

        var info = Assert.Single(container.Children, node => node.Kind == MarkdownSyntaxKind.CustomContainerInfo);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 8), info.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 8), block.InfoSourceSpan);

        var paragraph = Assert.Single(container.Children, node => node.Kind == MarkdownSyntaxKind.Paragraph);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 5), paragraph.SourceSpan);

        var closing = Assert.Single(container.Children, node => node.Kind == MarkdownSyntaxKind.CustomContainerClosingFence);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), closing.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), block.ClosingFenceSourceSpan);
        Assert.Equal(MarkdownSyntaxKind.CustomContainerOpeningFence, result.FindDeepestNodeAtPosition(1, 2)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.CustomContainerInfo, result.FindDeepestNodeAtPosition(1, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(2, 3)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.CustomContainerClosingFence, result.FindDeepestNodeAtPosition(3, 2)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Maps_ListItem_CustomContainer_Fences_Info_And_Children() {
        var markdown = """
- item
  ::: note
  hello
  :::
""";
        var options = MarkdownLoadOptions.CreatePortableProfile();
        options.CustomContainers = true;

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);

        var list = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.UnorderedList, list.Kind);
        var listItem = Assert.Single(list.Children, node => node.Kind == MarkdownSyntaxKind.ListItem);
        var container = Assert.Single(listItem.Children, node => node.Kind == MarkdownSyntaxKind.CustomContainer);
        var block = Assert.IsType<CustomContainerBlock>(container.AssociatedObject);
        Assert.Equal(new MarkdownSourceSpan(2, 3, 4, 5), container.SourceSpan);
        Assert.Equal("note", block.Name);

        var opening = Assert.Single(container.Children, node => node.Kind == MarkdownSyntaxKind.CustomContainerOpeningFence);
        Assert.Equal(new MarkdownSourceSpan(2, 3, 2, 5), opening.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(2, 3, 2, 5), block.OpeningFenceSourceSpan);

        var info = Assert.Single(container.Children, node => node.Kind == MarkdownSyntaxKind.CustomContainerInfo);
        Assert.Equal(new MarkdownSourceSpan(2, 7, 2, 10), info.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(2, 7, 2, 10), block.InfoSourceSpan);

        var paragraph = Assert.Single(container.Children, node => node.Kind == MarkdownSyntaxKind.Paragraph);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 7), paragraph.SourceSpan);

        var closing = Assert.Single(container.Children, node => node.Kind == MarkdownSyntaxKind.CustomContainerClosingFence);
        Assert.Equal(new MarkdownSourceSpan(4, 3, 4, 5), closing.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(4, 3, 4, 5), block.ClosingFenceSourceSpan);
        Assert.Equal(MarkdownSyntaxKind.CustomContainerOpeningFence, result.FindDeepestNodeAtPosition(2, 4)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.CustomContainerInfo, result.FindDeepestNodeAtPosition(2, 8)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.InlineText, result.FindDeepestNodeAtPosition(3, 5)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.CustomContainerClosingFence, result.FindDeepestNodeAtPosition(4, 4)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Padded_Tilde_Fence_Info_SourceSpan() {
        var markdown = """
  ~~~~   json title="chart"
  {"value":1}
  ~~~~
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var code = Assert.Single(result.SyntaxTree.Children);
        var opening = Assert.Single(code.Children, child => child.Kind == MarkdownSyntaxKind.CodeFenceOpening);
        var info = Assert.Single(code.Children, child => child.Kind == MarkdownSyntaxKind.CodeFenceInfo);
        var closing = Assert.Single(code.Children, child => child.Kind == MarkdownSyntaxKind.CodeFenceClosing);

        Assert.Equal("~~~~", opening.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 6), opening.SourceSpan);
        Assert.Equal(MarkdownSyntaxKind.CodeFenceInfo, info.Kind);
        Assert.Equal("json title=\"chart\"", info.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 10, 1, 27), info.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 10, 1, 27), Assert.IsType<CodeBlock>(code.AssociatedObject).InfoStringSourceSpan);
        Assert.Equal(MarkdownSyntaxKind.CodeFenceInfo, result.FindDeepestNodeAtPosition(1, 12)!.Kind);
        Assert.Equal("~~~~", closing.Literal);
        Assert.Equal(new MarkdownSourceSpan(3, 3, 3, 6), closing.SourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Semantic_Fence_Info_And_Content_SourceSpans_On_Ast() {
        var options = new MarkdownLoadOptions();
        options.FencedBlockExtensions.Add(new MarkdownFencedBlockExtension(
            "mermaid",
            new[] { "mermaid" },
            context => new SemanticFencedBlock(MarkdownSemanticKinds.Mermaid, context.InfoString, context.Content, context.Caption)));
        var markdown = """
```mermaid
graph TD;
```
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown, options);

        var syntax = Assert.Single(result.SyntaxTree.Children);
        var semantic = Assert.IsType<SemanticFencedBlock>(syntax.AssociatedObject);
        var info = Assert.Single(syntax.Children, child => child.Kind == MarkdownSyntaxKind.CodeFenceInfo);
        var content = Assert.Single(syntax.Children, child => child.Kind == MarkdownSyntaxKind.CodeContent);

        Assert.Equal(MarkdownSyntaxKind.SemanticFencedBlock, syntax.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 3), semantic.OpeningFenceSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 10), info.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 10), semantic.InfoStringSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 9), content.SourceSpan);
        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 9), semantic.ContentSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), semantic.ClosingFenceSourceSpan);
    }

    [Fact]
    public void ParseWithSyntaxTree_Preserves_Raw_Fence_InfoString_Literal() {
        var markdown = """
```json title="chart"
{"value":1}
```
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var code = Assert.Single(result.SyntaxTree.Children);
        var info = Assert.Single(code.Children, child => child.Kind == MarkdownSyntaxKind.CodeFenceInfo);

        Assert.Equal(MarkdownSyntaxKind.CodeFenceInfo, info.Kind);
        Assert.Equal("json title=\"chart\"", info.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Indented_Code_Block_Structure() {
        var markdown = """
    line 1
    line 2
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var code = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.CodeBlock, code.Kind);
        Assert.Single(code.Children);

        var content = code.Children[0];
        Assert.Equal(MarkdownSyntaxKind.CodeContent, content.Kind);
        Assert.NotNull(content.SourceSpan);
        Assert.Equal(1, content.SourceSpan!.Value.StartLine);
        Assert.Equal(2, content.SourceSpan!.Value.EndLine);
        Assert.Equal("line 1\nline 2", content.Literal);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Image_Structure() {
        var markdown = """
![Alt text](https://example.com/image.png "Image title")
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var image = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Image, image.Kind);
        var imageBlock = Assert.IsType<ImageBlock>(image.AssociatedObject);
        Assert.NotNull(image.SourceSpan);
        Assert.Equal(1, image.SourceSpan!.Value.StartLine);
        Assert.Equal(1, image.SourceSpan!.Value.EndLine);
        Assert.Equal(3, image.Children.Count);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 10), imageBlock.AltSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 13, 1, 41), imageBlock.PathSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 44, 1, 54), imageBlock.TitleSourceSpan);
        Assert.Null(imageBlock.LinkUrlSourceSpan);
        Assert.Null(imageBlock.LinkTitleSourceSpan);

        var alt = image.Children[0];
        Assert.Equal(MarkdownSyntaxKind.ImageAlt, alt.Kind);
        Assert.Equal("Alt text", alt.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 10), alt.SourceSpan);

        var source = image.Children[1];
        Assert.Equal(MarkdownSyntaxKind.ImageSource, source.Kind);
        Assert.Equal("https://example.com/image.png", source.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 13, 1, 41), source.SourceSpan);

        var title = image.Children[2];
        Assert.Equal(MarkdownSyntaxKind.ImageTitle, title.Kind);
        Assert.Equal("Image title", title.Literal);
        Assert.Equal(new MarkdownSourceSpan(1, 44, 1, 54), title.SourceSpan);

        Assert.Equal(MarkdownSyntaxKind.ImageSource, result.FindDeepestNodeAtPosition(1, 20)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.ImageTitle, result.FindDeepestNodeAtPosition(1, 45)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Linked_Image_Block_Metadata() {
        var markdown = """
[![Alt text](https://example.com/image.png "Image title")](https://example.com/docs "Link title")
_Caption_
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var image = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.Image, image.Kind);
        var imageBlock = Assert.IsType<ImageBlock>(image.AssociatedObject);
        Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 11), imageBlock.AltSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 14, 1, 42), imageBlock.PathSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 45, 1, 55), imageBlock.TitleSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 60, 1, 83), imageBlock.LinkUrlSourceSpan);
        Assert.Equal(new MarkdownSourceSpan(1, 86, 1, 95), imageBlock.LinkTitleSourceSpan);

        Assert.Collection(image.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageAlt, node.Kind);
                Assert.Equal("Alt text", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 4, 1, 11), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageSource, node.Kind);
                Assert.Equal("https://example.com/image.png", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 14, 1, 42), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkTarget, node.Kind);
                Assert.Equal("https://example.com/docs", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 60, 1, 83), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkTitle, node.Kind);
                Assert.Equal("Link title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 86, 1, 95), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageTitle, node.Kind);
                Assert.Equal("Image title", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 45, 1, 55), node.SourceSpan);
            });
    }

    [Fact]
    public void HtmlImported_Image_SyntaxNode_Captures_Linked_Html_Metadata() {
        const string html = """
<figure>
  <a href="/docs/hero" title="Hero page" target="_blank" rel="nofollow sponsored">
    <img src="/img/hero.png" alt="Hero" title="View hero" />
  </a>
  <figcaption>Hero image</figcaption>
</figure>
""";

        var document = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://example.com/")
        });

        var image = Assert.IsType<ImageBlock>(Assert.Single(document.Blocks));
        var syntax = ((ISyntaxMarkdownBlock)image).BuildSyntaxNode(null);

        Assert.Collection(syntax.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageAlt, node.Kind);
                Assert.Equal("Hero", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageSource, node.Kind);
                Assert.Equal("https://example.com/img/hero.png", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkTarget, node.Kind);
                Assert.Equal("https://example.com/docs/hero", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkTitle, node.Kind);
                Assert.Equal("Hero page", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkHtmlTarget, node.Kind);
                Assert.Equal("_blank", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkHtmlRel, node.Kind);
                Assert.Equal("nofollow sponsored", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageTitle, node.Kind);
                Assert.Equal("View hero", node.Literal);
            });
    }

    [Fact]
    public void HtmlImported_Inline_Link_SyntaxNode_Captures_Linked_Html_Metadata() {
        const string html = """
<p><a href="/docs/hero" title="Hero docs" target="_blank" rel="nofollow sponsored">Read more</a></p>
""";

        var document = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://example.com/")
        });

        var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(document.Blocks));
        var syntax = ((ISyntaxMarkdownBlock)paragraph).BuildSyntaxNode(null);
        var link = Assert.Single(syntax.Children);

        Assert.Equal(MarkdownSyntaxKind.InlineLink, link.Kind);
        Assert.Collection(link.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineText, node.Kind);
                Assert.Equal("Read more", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTarget, node.Kind);
                Assert.Equal("https://example.com/docs/hero", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkTitle, node.Kind);
                Assert.Equal("Hero docs", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkHtmlTarget, node.Kind);
                Assert.Equal("_blank", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.InlineLinkHtmlRel, node.Kind);
                Assert.Equal("nofollow sponsored", node.Literal);
            });
    }

    [Fact]
    public void HtmlImported_Wrapped_Picture_SyntaxNode_Captures_Linked_Html_Metadata() {
        const string html = """
<figure>
  <a href="/docs/hero" title="Hero page" target="_blank" rel="nofollow sponsored">
    <div class="media-wrap">
      <picture>
        <source srcset="/img/hero.webp" type="image/webp" />
        <img src="/img/hero.png" alt="Hero" title="View hero" />
      </picture>
    </div>
  </a>
  <figcaption>Hero image</figcaption>
</figure>
""";

        var document = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://example.com/")
        });

        var image = Assert.IsType<ImageBlock>(Assert.Single(document.Blocks));
        var syntax = ((ISyntaxMarkdownBlock)image).BuildSyntaxNode(null);

        Assert.Collection(syntax.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageAlt, node.Kind);
                Assert.Equal("Hero", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageSource, node.Kind);
                Assert.Equal("https://example.com/img/hero.webp", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkTarget, node.Kind);
                Assert.Equal("https://example.com/docs/hero", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkTitle, node.Kind);
                Assert.Equal("Hero page", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkHtmlTarget, node.Kind);
                Assert.Equal("_blank", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageLinkHtmlRel, node.Kind);
                Assert.Equal("nofollow sponsored", node.Literal);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.ImageTitle, node.Kind);
                Assert.Equal("View hero", node.Literal);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Front_Matter_Block() {
        var markdown = """
--- 
title: Sample
---
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var frontMatter = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.FrontMatter, frontMatter.Kind);
        Assert.NotNull(frontMatter.SourceSpan);
        Assert.Equal(1, frontMatter.SourceSpan!.Value.StartLine);
        Assert.Equal(3, frontMatter.SourceSpan!.Value.EndLine);
        Assert.Equal("--- \ntitle: Sample\n---", frontMatter.Literal!.Replace("\r\n", "\n"));
        Assert.Collection(frontMatter.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.FrontMatterOpeningFence, node.Kind);
                Assert.Equal("---", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 3), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.FrontMatterEntry, node.Kind);
                Assert.Null(node.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 13), node.SourceSpan);
                Assert.Collection(node.Children,
                    child => {
                        Assert.Equal(MarkdownSyntaxKind.FrontMatterKey, child.Kind);
                        Assert.Equal("title", child.Literal);
                        Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 5), child.SourceSpan);
                    },
                    child => {
                        Assert.Equal(MarkdownSyntaxKind.FrontMatterValue, child.Kind);
                        Assert.Equal("Sample", child.Literal);
                        Assert.Equal(new MarkdownSourceSpan(2, 8, 2, 13), child.SourceSpan);
                    });
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.FrontMatterBody, node.Kind);
                Assert.Equal("title: Sample", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 13), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.FrontMatterClosingFence, node.Kind);
                Assert.Equal("---", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), node.SourceSpan);
            });
        Assert.Equal(MarkdownSyntaxKind.FrontMatterOpeningFence, result.FindDeepestNodeAtPosition(1, 2)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.FrontMatterKey, result.FindDeepestNodeAtPosition(2, 2)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.FrontMatterEntry, result.FindDeepestNodeAtPosition(2, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.FrontMatterValue, result.FindDeepestNodeAtPosition(2, 9)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.FrontMatterClosingFence, result.FindDeepestNodeAtPosition(3, 2)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Html_Comment_Block() {
        const string markdown = "<!-- keep me -->";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var comment = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.HtmlComment, comment.Kind);
        Assert.NotNull(comment.SourceSpan);
        Assert.Equal(1, comment.SourceSpan!.Value.StartLine);
        Assert.Equal(1, comment.SourceSpan!.Value.EndLine);
        Assert.Equal(NormalizeLineEndings(markdown), NormalizeLineEndings(Assert.IsType<string>(comment.Literal)));
        Assert.Collection(comment.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlCommentOpeningMarker, node.Kind);
                Assert.Equal("<!--", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 4), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlCommentBody, node.Kind);
                Assert.Equal(" keep me ", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 5, 1, 13), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlCommentClosingMarker, node.Kind);
                Assert.Equal("-->", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 14, 1, 16), node.SourceSpan);
            });
        Assert.Equal(MarkdownSyntaxKind.HtmlCommentOpeningMarker, result.FindDeepestNodeAtPosition(1, 2)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.HtmlCommentBody, result.FindDeepestNodeAtPosition(1, 7)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.HtmlCommentClosingMarker, result.FindDeepestNodeAtPosition(1, 15)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Multiline_Html_Comment_Markers_And_Body() {
        const string markdown = """
<!-- keep
this comment
-->
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var comment = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.HtmlComment, comment.Kind);
        Assert.Equal(NormalizeLineEndings(markdown), NormalizeLineEndings(Assert.IsType<string>(comment.Literal)));
        Assert.Collection(comment.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlCommentOpeningMarker, node.Kind);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 4), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlCommentBody, node.Kind);
                Assert.Equal(" keep\nthis comment", NormalizeLineEndings(Assert.IsType<string>(node.Literal)));
                Assert.Equal(new MarkdownSourceSpan(1, 5, 2, 12), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlCommentClosingMarker, node.Kind);
                Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), node.SourceSpan);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Html_Raw_Block() {
        const string markdown = "<div>Raw</div>";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var rawHtml = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.HtmlRaw, rawHtml.Kind);
        Assert.NotNull(rawHtml.SourceSpan);
        Assert.Equal(1, rawHtml.SourceSpan!.Value.StartLine);
        Assert.Equal(1, rawHtml.SourceSpan!.Value.EndLine);
        Assert.Equal(markdown, rawHtml.Literal);
        Assert.Collection(
            rawHtml.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawOpeningTag, node.Kind);
                Assert.Equal("<div>", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 5), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawBody, node.Kind);
                Assert.Equal("Raw", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 6, 1, 8), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawClosingTag, node.Kind);
                Assert.Equal("</div>", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 9, 1, 14), node.SourceSpan);
            });
        Assert.Equal(MarkdownSyntaxKind.HtmlRawOpeningTag, result.FindDeepestNodeAtPosition(1, 2)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.HtmlRawBody, result.FindDeepestNodeAtPosition(1, 7)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.HtmlRawClosingTag, result.FindDeepestNodeAtPosition(1, 10)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Html_Raw_Tag_Frame_Across_Lines() {
        const string markdown = """
<div>
Raw body
</div>
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var rawHtml = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.HtmlRaw, rawHtml.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 6), rawHtml.SourceSpan);
        Assert.Equal("<div>\nRaw body\n</div>", rawHtml.Literal);
        Assert.Collection(
            rawHtml.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawOpeningTag, node.Kind);
                Assert.Equal("<div>", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 5), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawBody, node.Kind);
                Assert.Equal("Raw body", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 8), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawClosingTag, node.Kind);
                Assert.Equal("</div>", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 6), node.SourceSpan);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Html_Raw_Processing_Instruction_Frame() {
        const string markdown = """
<?php

  echo '>';

?>
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var rawHtml = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.HtmlRaw, rawHtml.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 5, 2), rawHtml.SourceSpan);
        Assert.Collection(
            rawHtml.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawOpeningMarker, node.Kind);
                Assert.Equal("<?", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 2), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawBody, node.Kind);
                Assert.Equal("php\n\n  echo '>';", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 3, 3, 11), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawClosingMarker, node.Kind);
                Assert.Equal("?>", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(5, 1, 5, 2), node.SourceSpan);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Html_Raw_CData_Frame() {
        const string markdown = """
<![CDATA[
x < y
]]>
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var rawHtml = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.HtmlRaw, rawHtml.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 3, 3), rawHtml.SourceSpan);
        Assert.Collection(
            rawHtml.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawOpeningMarker, node.Kind);
                Assert.Equal("<![CDATA[", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 9), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawBody, node.Kind);
                Assert.Equal("x < y", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 5), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawClosingMarker, node.Kind);
                Assert.Equal("]]>", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(3, 1, 3, 3), node.SourceSpan);
            });
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Html_Raw_Declaration_Frame() {
        const string markdown = "<!DOCTYPE html>";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var rawHtml = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.HtmlRaw, rawHtml.Kind);
        Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 15), rawHtml.SourceSpan);
        Assert.Collection(
            rawHtml.Children,
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawOpeningMarker, node.Kind);
                Assert.Equal("<!", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 2), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawBody, node.Kind);
                Assert.Equal("DOCTYPE html", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 3, 1, 14), node.SourceSpan);
            },
            node => {
                Assert.Equal(MarkdownSyntaxKind.HtmlRawClosingMarker, node.Kind);
                Assert.Equal(">", node.Literal);
                Assert.Equal(new MarkdownSourceSpan(1, 15, 1, 15), node.SourceSpan);
            });
        Assert.Equal(MarkdownSyntaxKind.HtmlRawOpeningMarker, result.FindDeepestNodeAtPosition(1, 2)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.HtmlRawBody, result.FindDeepestNodeAtPosition(1, 6)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.HtmlRawClosingMarker, result.FindDeepestNodeAtPosition(1, 15)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Captures_Toc_Placeholder_Block() {
        const string markdown = "[TOC]";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var tocPlaceholder = Assert.Single(result.SyntaxTree.Children);
        Assert.Equal(MarkdownSyntaxKind.TocPlaceholder, tocPlaceholder.Kind);
        Assert.NotNull(tocPlaceholder.SourceSpan);
        Assert.Equal(1, tocPlaceholder.SourceSpan!.Value.StartLine);
        Assert.Equal(1, tocPlaceholder.SourceSpan!.Value.EndLine);
        Assert.Null(tocPlaceholder.Literal);
        Assert.Empty(tocPlaceholder.Children);
    }

    [Fact]
    public void ParseWithSyntaxTree_Finds_Deepest_Node_By_Line() {
        var markdown = """
# Title

- lead
  continued

  > quoted
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var titleNode = result.SyntaxTree.FindDeepestNodeAtLine(1);
        Assert.NotNull(titleNode);
        Assert.Equal(MarkdownSyntaxKind.InlineText, titleNode!.Kind);
        Assert.Equal("Title", titleNode.Literal);

        var leadNode = result.SyntaxTree.FindDeepestNodeAtLine(3);
        Assert.NotNull(leadNode);
        Assert.Equal(MarkdownSyntaxKind.InlineText, leadNode!.Kind);
        Assert.Equal("lead continued", leadNode.Literal);

        var quoteNode = result.SyntaxTree.FindDeepestNodeAtLine(6);
        Assert.NotNull(quoteNode);
        Assert.Equal(MarkdownSyntaxKind.InlineText, quoteNode!.Kind);
        Assert.Equal("quoted", quoteNode.Literal);

        Assert.Null(result.SyntaxTree.FindDeepestNodeAtLine(99));
    }

    [Fact]
    public void ParseWithSyntaxTree_Enumerates_Descendants_And_Self() {
        var markdown = """
Paragraph
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var kinds = result.SyntaxTree.DescendantsAndSelf().Select(node => node.Kind).ToArray();

        Assert.Equal(new[] { MarkdownSyntaxKind.Document, MarkdownSyntaxKind.Paragraph, MarkdownSyntaxKind.InlineText }, kinds);
    }

    [Fact]
    public void ParseWithSyntaxTree_Finds_Node_Path_By_Line() {
        var markdown = """
> [!TIP] Title
> - item
>   continued
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var path = result.SyntaxTree.FindNodePathAtLine(3).Select(node => node.Kind).ToArray();

        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.Callout,
            MarkdownSyntaxKind.UnorderedList,
            MarkdownSyntaxKind.ListItem,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineText
        }, path);

        Assert.Empty(result.SyntaxTree.FindNodePathAtLine(99));
    }

    [Fact]
    public void ParseWithSyntaxTree_Finds_Nearest_Block_By_Line() {
        var markdown = """
```csharp
Console.WriteLine();
```

![Alt](image.png "Image title")
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var codeDeepest = result.FindDeepestNodeAtLine(1);
        Assert.NotNull(codeDeepest);
        Assert.Equal(MarkdownSyntaxKind.CodeFenceOpening, codeDeepest!.Kind);

        var codeInfo = result.FindDeepestNodeAtPosition(1, 4);
        Assert.NotNull(codeInfo);
        Assert.Equal(MarkdownSyntaxKind.CodeFenceInfo, codeInfo!.Kind);

        var codeBlock = result.FindNearestBlockAtLine(1);
        Assert.NotNull(codeBlock);
        Assert.Equal(MarkdownSyntaxKind.CodeBlock, codeBlock!.Kind);

        var imageDeepest = result.FindDeepestNodeAtLine(5);
        Assert.NotNull(imageDeepest);
        Assert.Equal(MarkdownSyntaxKind.ImageAlt, imageDeepest!.Kind);

        var imageBlock = result.FindNearestBlockAtLine(5);
        Assert.NotNull(imageBlock);
        Assert.Equal(MarkdownSyntaxKind.Image, imageBlock!.Kind);

        Assert.Null(result.FindNearestBlockAtLine(99));
    }

    [Fact]
    public void ParseWithSyntaxTree_Result_Provides_Line_Lookup_Helpers() {
        var markdown = """
# Title

Paragraph
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var deepest = result.FindDeepestNodeAtLine(3);
        Assert.NotNull(deepest);
        Assert.Equal(MarkdownSyntaxKind.InlineText, deepest!.Kind);
        Assert.Equal("Paragraph", deepest.Literal);

        var path = result.FindNodePathAtLine(1).Select(node => node.Kind).ToArray();
        Assert.Equal(new[] { MarkdownSyntaxKind.Document, MarkdownSyntaxKind.Heading, MarkdownSyntaxKind.HeadingText, MarkdownSyntaxKind.InlineText }, path);

        var nearest = result.FindNearestBlockAtLine(1);
        Assert.NotNull(nearest);
        Assert.Equal(MarkdownSyntaxKind.Heading, nearest!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Finds_Deepest_Node_By_Span() {
        var markdown = """
> [!TIP] Title
> - item
>   continued
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var deepest = result.FindDeepestNodeContainingSpan(new MarkdownSourceSpan(2, 3));
        Assert.NotNull(deepest);
        Assert.Equal(MarkdownSyntaxKind.InlineText, deepest!.Kind);
        Assert.Equal("item continued", deepest.Literal);

        var path = result.FindNodePathContainingSpan(new MarkdownSourceSpan(2, 3)).Select(node => node.Kind).ToArray();
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.Callout,
            MarkdownSyntaxKind.UnorderedList,
            MarkdownSyntaxKind.ListItem,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineText
        }, path);

        Assert.Null(result.FindDeepestNodeContainingSpan(new MarkdownSourceSpan(50, 51)));
        Assert.Empty(result.FindNodePathContainingSpan(new MarkdownSourceSpan(50, 51)));
    }

    [Fact]
    public void ParseWithSyntaxTree_Finds_Deepest_Node_By_Overlapping_Span() {
        var markdown = """
# Title

Paragraph text
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var deepest = result.FindDeepestNodeOverlappingSpan(new MarkdownSourceSpan(1, 2));
        Assert.NotNull(deepest);
        Assert.Equal(MarkdownSyntaxKind.InlineText, deepest!.Kind);
        Assert.Equal("Title", deepest.Literal);

        var path = result.FindNodePathOverlappingSpan(new MarkdownSourceSpan(2, 3)).Select(node => node.Kind).ToArray();
        Assert.Equal(new[] {
            MarkdownSyntaxKind.Document,
            MarkdownSyntaxKind.Paragraph,
            MarkdownSyntaxKind.InlineText
        }, path);

        Assert.Null(result.FindDeepestNodeOverlappingSpan(new MarkdownSourceSpan(50, 51)));
        Assert.Empty(result.FindNodePathOverlappingSpan(new MarkdownSourceSpan(50, 51)));
    }

    [Fact]
    public void ParseWithSyntaxTree_Finds_Nearest_Block_By_Span() {
        var markdown = """
```csharp
Console.WriteLine();
```

![Alt](image.png "Image title")
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        var codeBlock = result.FindNearestBlockContainingSpan(new MarkdownSourceSpan(1, 1));
        Assert.NotNull(codeBlock);
        Assert.Equal(MarkdownSyntaxKind.CodeBlock, codeBlock!.Kind);

        var imageBlock = result.FindNearestBlockOverlappingSpan(new MarkdownSourceSpan(5, 5));
        Assert.NotNull(imageBlock);
        Assert.Equal(MarkdownSyntaxKind.Image, imageBlock!.Kind);

        Assert.Null(result.FindNearestBlockContainingSpan(new MarkdownSourceSpan(50, 51)));
        Assert.Null(result.FindNearestBlockOverlappingSpan(new MarkdownSourceSpan(50, 51)));
    }

    [Fact]
    public void ParseWithSyntaxTree_Finds_TableCell_As_Nearest_Block_For_Structured_Cell_Span() {
        const string markdown = """
| Section | Notes |
| --- | --- |
| Alpha | Intro<br><br>> Quoted<br><br>- first<br>- second |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
        var table = Assert.IsType<TableBlock>(Assert.Single(result.Document.Blocks));
        var cell = table.GetCell(0, 1);

        Assert.NotNull(cell);
        Assert.Equal(new MarkdownSourceSpan(3, 11, 3, 58), cell!.SourceSpan);

        var nearestContaining = result.FindNearestBlockContainingSpan(cell.SourceSpan!.Value);
        Assert.NotNull(nearestContaining);
        Assert.Equal(MarkdownSyntaxKind.TableCell, nearestContaining!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Finds_TableCell_As_Nearest_Block_For_Positions_Between_Structured_Cell_Children() {
        const string markdown = """
| Section | Notes |
| --- | --- |
| Alpha | Intro<br><br>> Quoted<br><br>- first<br>- second |
""";

        var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Equal(MarkdownSyntaxKind.TableCell, result.FindNearestBlockAtPosition(3, 16)!.Kind);
        Assert.Equal(MarkdownSyntaxKind.TableCell, result.FindNearestBlockAtPosition(3, 32)!.Kind);
    }

    [Fact]
    public void ParseWithSyntaxTree_Preserves_Existing_Object_Model_Output() {
        var markdown = """
> quote

Term: Definition
""";

        var expected = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);
        var detailed = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);

        Assert.Equal(expected.Blocks.Count, detailed.Document.Blocks.Count);
        Assert.Equal(expected.ToMarkdown(), detailed.Document.ToMarkdown());
    }

    private sealed class RewriteFirstParagraphTransform(string text) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            var rewritten = MarkdownDocument.Create();
            if (document.DocumentHeader != null) {
                rewritten.Add(document.DocumentHeader);
            }

            for (var i = 0; i < document.Blocks.Count; i++) {
                if (i == 0) {
                    rewritten.Add(new ParagraphBlock(new InlineSequence().Text(text)));
                } else {
                    rewritten.Add(document.Blocks[i]);
                }
            }

            return rewritten;
        }
    }

    private sealed class AppendParagraphTransform(string text) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            document.Add(new ParagraphBlock(new InlineSequence().Text(text)));
            return document;
        }
    }

    private sealed class RewriteFirstTwoParagraphsTransform(string firstText, string secondText) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            var rewritten = MarkdownDocument.Create();
            if (document.DocumentHeader != null) {
                rewritten.Add(document.DocumentHeader);
            }

            for (var i = 0; i < document.Blocks.Count; i++) {
                if (i == 0) {
                    rewritten.Add(new ParagraphBlock(new InlineSequence().Text(firstText)));
                } else if (i == 1) {
                    rewritten.Add(new ParagraphBlock(new InlineSequence().Text(secondText)));
                } else {
                    rewritten.Add(document.Blocks[i]);
                }
            }

            return rewritten;
        }
    }

    private sealed class RewriteSecondParagraphTransform(string text) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            var rewritten = MarkdownDocument.Create();
            if (document.DocumentHeader != null) {
                rewritten.Add(document.DocumentHeader);
            }

            for (var i = 0; i < document.Blocks.Count; i++) {
                if (i == 1) {
                    rewritten.Add(new ParagraphBlock(new InlineSequence().Text(text)));
                } else {
                    rewritten.Add(document.Blocks[i]);
                }
            }

            return rewritten;
        }
    }

    private sealed class MergeFirstTwoParagraphsTransform(string text) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            var rewritten = MarkdownDocument.Create();
            if (document.DocumentHeader != null) {
                rewritten.Add(document.DocumentHeader);
            }

            for (var i = 0; i < document.Blocks.Count; i++) {
                if (i == 0) {
                    rewritten.Add(new ParagraphBlock(new InlineSequence().Text(text)));
                } else if (i > 1) {
                    rewritten.Add(document.Blocks[i]);
                }
            }

            return rewritten;
        }
    }

    private static void AssertSemanticObjectsHaveSourceSpans(params MarkdownObject[] objects) {
        Assert.NotEmpty(objects);
        for (int i = 0; i < objects.Length; i++) {
            Assert.True(
                objects[i].SourceSpan.HasValue,
                $"Expected {objects[i].GetType().Name} at index {i} to have a semantic source span.");
        }
    }

    private sealed class RewriteDefinitionListDefinitionsTransform(string text) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            var rewritten = MarkdownDocument.Create();
            if (document.DocumentHeader != null) {
                rewritten.Add(document.DocumentHeader);
            }

            foreach (var block in document.Blocks) {
                if (block is not DefinitionListBlock definitionList) {
                    rewritten.Add(block);
                    continue;
                }

                var rebuilt = new DefinitionListBlock();
                foreach (var entry in definitionList.Entries) {
                    rebuilt.AddEntry(new DefinitionListEntry(
                        entry.Term,
                        new[] { new ParagraphBlock(new InlineSequence().Text(text)) }));
                }

                rewritten.Add(rebuilt);
            }

            return rewritten;
        }
    }

    private sealed class RewriteNestedParagraphsTransform(string text) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            MarkdownDocumentBlockRewriter.RewriteDocument(document, block =>
                block is ParagraphBlock
                    ? new ParagraphBlock(new InlineSequence().Text(text))
                    : block);
            return document;
        }
    }

    private sealed class MergeFirstTwoParagraphsInNestedBlockListsTransform(string text) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            MarkdownDocumentBlockListExpander.RewriteDocument(document, context, (blocks, _) => {
                if (blocks.Count >= 2
                    && blocks[0] is ParagraphBlock
                    && blocks[1] is ParagraphBlock) {
                    return new List<IMarkdownBlock> {
                        new ParagraphBlock(new InlineSequence().Text(text))
                    };
                }

                return blocks.ToList();
            });
            return document;
        }
    }

    private sealed class SplitFirstParagraphInNestedBlockListsTransform(string firstText, string secondText) : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            MarkdownDocumentBlockListExpander.RewriteDocument(document, context, (blocks, _) => {
                if (blocks.Count == 1 && blocks[0] is ParagraphBlock) {
                    return new List<IMarkdownBlock> {
                        new ParagraphBlock(new InlineSequence().Text(firstText)),
                        new ParagraphBlock(new InlineSequence().Text(secondText))
                    };
                }

                return blocks.ToList();
            });
            return document;
        }
    }

    private sealed class CaptureQuoteSyntaxAndBlockSpansTransform : IMarkdownDocumentTransform {
        public MarkdownSourceSpan? SyntaxTreeParagraphSpan { get; private set; }
        public MarkdownSourceSpan? BlockParagraphSpan { get; private set; }

        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) {
            var quoteSyntax = Assert.Single(context.SyntaxTree!.Children);
            SyntaxTreeParagraphSpan = Assert.Single(quoteSyntax.Children, child => child.Kind == MarkdownSyntaxKind.Paragraph).SourceSpan;

            var quoteBlock = Assert.IsType<QuoteBlock>(Assert.Single(document.Blocks));
            BlockParagraphSpan = Assert.IsType<ParagraphBlock>(Assert.Single(quoteBlock.ChildBlocks)).SourceSpan;
            return document;
        }
    }


    private sealed class CollectingMarkdownVisitor : MarkdownVisitor {
        public List<string> NodeKinds { get; } = new List<string>();

        protected override void DefaultVisit(MarkdownObject node) {
            NodeKinds.Add(node.GetType().Name);
            base.DefaultVisit(node);
        }
    }

    private sealed class ReplaceParagraphRewriter(string text) : MarkdownRewriter {
        protected override IMarkdownBlock RewriteCurrentBlock(IMarkdownBlock block) =>
            block is ParagraphBlock
                ? new ParagraphBlock(new InlineSequence().Text(text))
                : block;
    }

    private sealed class IdentityMarkdownRewriter : MarkdownRewriter {
    }

    private sealed class DoubleBraceInline(InlineSequence inlines) : MarkdownInline, IRenderableMarkdownInline, IContextualHtmlMarkdownInline, IPlainTextMarkdownInline, IInlineContainerMarkdownInline, ISyntaxMarkdownInline {
        public InlineSequence Inlines { get; } = inlines ?? new InlineSequence();

        public string RenderMarkdown() => "{{" + Inlines.RenderMarkdown() + "}}";

        public string RenderHtml() => "<span data-inline=\"double-brace\">" + Inlines.RenderHtml() + "</span>";

        string IContextualHtmlMarkdownInline.RenderHtml(MarkdownHtmlExportOptions options) =>
            "<span data-inline=\"double-brace\" data-title=\""
            + System.Net.WebUtility.HtmlEncode(options.Title)
            + "\">"
            + Inlines.RenderHtml()
            + "</span>";

        public void AppendPlainText(System.Text.StringBuilder sb) => InlinePlainText.AppendPlainText(sb, Inlines);

        public MarkdownSyntaxNode BuildSyntaxNode(MarkdownInlineSyntaxBuilderContext context, MarkdownSourceSpan? span) {
            var children = context.BuildChildren(Inlines);
            return new MarkdownSyntaxNode(
                MarkdownSyntaxKind.Unknown,
                span ?? context.GetAggregateSpan(children),
                literal: RenderMarkdown(),
                children: children,
                associatedObject: this,
                customKind: "double-brace");
        }

        InlineSequence? IInlineContainerMarkdownInline.NestedInlines => Inlines;
    }

    private static bool TryParseDoubleBraceInline(MarkdownInlineParserContext context, out MarkdownInlineParseResult result) {
        result = default;
        if (context.CurrentChar != '{'
            || context.Position + 1 >= context.Text.Length
            || context.Text[context.Position + 1] != '{') {
            return false;
        }

        var closing = context.Text.IndexOf("}}", context.Position + 2, StringComparison.Ordinal);
        if (closing < 0) {
            return false;
        }

        var innerLength = closing - (context.Position + 2);
        var nested = context.ParseNestedInlines(2, innerLength);
        result = new MarkdownInlineParseResult(new DoubleBraceInline(nested), closing + 2 - context.Position);
        return true;
    }

    private static string NormalizeLineEndings(string value) => value.Replace("\r\n", "\n");
}
