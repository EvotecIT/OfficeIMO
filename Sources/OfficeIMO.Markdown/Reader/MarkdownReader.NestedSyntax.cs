using System.Text;
// Intentionally avoid heavy regex use; simple scanning is used for resilience and speed.

namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private static (IReadOnlyList<IMarkdownBlock> Blocks, IReadOnlyList<MarkdownSyntaxNode> SyntaxChildren) ParseNestedMarkdownBlocks(
        string markdown,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        int lineOffset,
        bool suppressBlockGenericAttributes = false) {

        var nestedOptions = options.FrontMatter
            ? GetSharedOptionsWithoutFrontMatter(options, state)
            : options;
        var nestedState = CreateNestedState(state, options);
        nestedState.SuppressBlockGenericAttributes = suppressBlockGenericAttributes;
        List<MarkdownSyntaxNode>? syntaxChildren = state.CaptureSyntaxTree
            ? new List<MarkdownSyntaxNode>()
            : null;
        var nestedDoc = ParseInternal(markdown, nestedOptions, nestedState, allowFrontMatter: false, out _, out _, syntaxChildren, lineOffset: lineOffset, applyDocumentTransforms: false);
        return (nestedDoc.Blocks, syntaxChildren != null
            ? syntaxChildren
            : Array.Empty<MarkdownSyntaxNode>());
    }

    private static (IReadOnlyList<IMarkdownBlock> Blocks, IReadOnlyList<MarkdownSyntaxNode> SyntaxChildren) ParseNestedMarkdownBlocks(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        IReadOnlyCollection<int>? suppressedParagraphGenericAttributeStartLines = null,
        bool suppressBlockGenericAttributes = false) {
        if (sourceLines == null || sourceLines.Count == 0) {
            return (Array.Empty<IMarkdownBlock>(), Array.Empty<MarkdownSyntaxNode>());
        }

        var nestedOptions = options.FrontMatter
            ? GetSharedOptionsWithoutFrontMatter(options, state)
            : options;
        // A semantic parse reads the container's lines directly when joining and re-splitting
        // them would give the same lines back.
        string[]? preparedLines = state.CaptureSyntaxTree || state.CaptureBlockSourceSpans
            ? null
            : TryGetPreparedNestedLines(sourceLines, nestedOptions);
        var markdown = preparedLines != null
            ? string.Empty
            : string.Join("\n", sourceLines.Select(line => line.Text ?? string.Empty));
        var nestedState = CreateNestedState(state, options);
        nestedState.SuppressBlockGenericAttributes = suppressBlockGenericAttributes;
        nestedState.LastInputLineIsContent = true;
        if (state.CaptureSyntaxTree) {
            nestedState.SourceLineAbsoluteNumbers = sourceLines.Select(line => line.AbsoluteLine).ToArray();
        }
        nestedState.LazyQuoteContinuationLines.Clear();
        nestedState.QuoteContainerLines.Clear();
        nestedState.SuppressedSetextHeadingUnderlineLines.Clear();
        nestedState.SuppressedParagraphGenericAttributeStartLines.Clear();
        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
            if (sourceLines[lineIndex].IsLazyQuoteContinuation) {
                nestedState.LazyQuoteContinuationLines.Add(lineIndex);
            }

            if (sourceLines[lineIndex].IsQuoteContainerLine) {
                nestedState.QuoteContainerLines.Add(lineIndex);
            }

            if (ShouldSuppressNestedLazySetextHeadingUnderline(sourceLines, lineIndex)) {
                nestedState.SuppressedSetextHeadingUnderlineLines.Add(lineIndex);
            }
        }

        if (suppressedParagraphGenericAttributeStartLines != null) {
            foreach (var lineIndex in suppressedParagraphGenericAttributeStartLines) {
                nestedState.SuppressedParagraphGenericAttributeStartLines.Add(lineIndex);
            }
        }

        List<MarkdownSyntaxNode>? syntaxChildren = state.CaptureSyntaxTree
            ? new List<MarkdownSyntaxNode>()
            : null;
        var nestedDoc = ParseInternal(markdown, nestedOptions, nestedState, allowFrontMatter: false, out _, out _, syntaxChildren, lineOffset: 0, applyDocumentTransforms: false, preparedLines: preparedLines);
        if (syntaxChildren == null) {
            return (nestedDoc.Blocks, Array.Empty<MarkdownSyntaxNode>());
        }

        var remappedSyntaxChildren = RemapNestedSyntaxNodes(sourceLines, syntaxChildren);
        var remappedSyntaxTree = BuildDocumentSyntaxTree(remappedSyntaxChildren, nestedDoc);
        SynchronizeOwnedSyntaxCaches(remappedSyntaxTree);
        MarkdownObjectTreeBinder.BindDocument(nestedDoc, remappedSyntaxTree);
        return (nestedDoc.Blocks, remappedSyntaxChildren);
    }

    // The lines ParseInternal would split from the joined container text, or null when preparing
    // that text could change it: tabs are expanded, line endings and a leading BOM are handled,
    // pre-parse normalization rewrites text, and the limits must report on the joined input.
    private static string[]? TryGetPreparedNestedLines(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        MarkdownLoadOptions options) {
        if (options.MaxNestingDepth < 1
            || options.InputNormalization?.NormalizeCompactHeadingBoundaries == true
            || CreatePreParseNormalizationOptions(options.InputNormalization) != null) {
            return null;
        }

        var lines = new string[sourceLines.Count];
        long joinedLength = Math.Max(0, sourceLines.Count - 1);
        for (int index = 0; index < lines.Length; index++) {
            string text = sourceLines[index].Text ?? string.Empty;
            if (text.IndexOfAny(PreparedLineRejectedCharacters) >= 0) {
                return null;
            }

            joinedLength += text.Length;
            lines[index] = text;
        }

        if (joinedLength == 0
            || (lines[0].Length > 0 && lines[0][0] == '\uFEFF')
            || (options.MaxInputCharacters.HasValue && joinedLength > options.MaxInputCharacters.Value)) {
            return null;
        }

        return lines;
    }

    private static readonly char[] PreparedLineRejectedCharacters = { '\t', '\r', '\n' };

    private static void EnsureNestingDepthAvailable(
        MarkdownReaderState state,
        MarkdownLoadOptions options) {
        if (options.MaxNestingDepth < 1) {
            throw new ArgumentOutOfRangeException(
                nameof(options.MaxNestingDepth),
                options.MaxNestingDepth,
                "MaxNestingDepth must be greater than zero.");
        }
        if (state.NestedBlockDepth >= options.MaxNestingDepth) {
            throw new OfficeLimitExceededException(MarkdownDocument.LimitOwner, nameof(options.MaxNestingDepth), options.MaxNestingDepth,
                message: $"Markdown block nesting exceeds MaxNestingDepth ({options.MaxNestingDepth}).");
        }
    }

    // Inline containers are built with an explicit frame stack, but the syntax builder, renderers,
    // writers and visitors descend them recursively. Rejecting the tree here keeps every consumer
    // within the same bound that MaxNestingDepth already gives block containers.
    private static void EnsureInlineNestingDepthAvailable(
        InlineSequence sequence,
        MarkdownLoadOptions options) {
        int maximumDepth = options.MaxNestingDepth;
        // Every inline parse ends here, so the walk reuses one stack per thread. It takes the stack
        // while walking, so a walk started from inside another one gets its own.
        var pending = t_inlineNestingPending ?? new Stack<(InlineSequence Sequence, int Depth)>();
        t_inlineNestingPending = null;
        var current = sequence;
        int depth = 0;
        int largestPendingCount = 0;
        while (true) {
            for (int i = 0; i < current.NodeCount; i++) {
                if (current.NodeAt(i) is not IInlineContainerMarkdownInline container
                    || container.NestedInlines is not InlineSequence nested
                    || nested.NodeCount == 0) {
                    continue;
                }

                if (depth >= maximumDepth) {
                    throw new OfficeLimitExceededException(MarkdownDocument.LimitOwner, nameof(options.MaxNestingDepth), maximumDepth,
                        message: $"Markdown inline nesting exceeds MaxNestingDepth ({maximumDepth}).");
                }

                if (!HasInlineContainer(nested)) {
                    continue;
                }

                pending.Push((nested, depth + 1));
                largestPendingCount = Math.Max(largestPendingCount, pending.Count);
            }

            if (pending.Count == 0) {
                if (largestPendingCount <= MaximumRetainedInlineNestingPending) {
                    t_inlineNestingPending = pending;
                }

                return;
            }

            (current, depth) = pending.Pop();
        }
    }

    // Most containers hold only text, and those need no visit of their own.
    private static bool HasInlineContainer(InlineSequence sequence) {
        for (int i = 0; i < sequence.NodeCount; i++) {
            if (sequence.NodeAt(i) is IInlineContainerMarkdownInline) {
                return true;
            }
        }

        return false;
    }

    private const int MaximumRetainedInlineNestingPending = 256;
    [ThreadStatic] private static Stack<(InlineSequence Sequence, int Depth)>? t_inlineNestingPending;

    private static MarkdownReaderState CreateNestedState(
        MarkdownReaderState state,
        MarkdownLoadOptions options) {
        EnsureNestingDepthAvailable(state, options);

        MarkdownReaderState nested = CloneState(state);
        nested.NestedBlockDepth = state.NestedBlockDepth + 1;
        // The lines of a nested parse start at their container's content.
        nested.ListMarkerIndentOffset = 0;
        return nested;
    }

    private static bool ShouldSuppressNestedLazySetextHeadingUnderline(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        int lineIndex) {
        if (sourceLines == null ||
            lineIndex <= 0 ||
            lineIndex >= sourceLines.Count ||
            !sourceLines[lineIndex].IsLazyQuoteContinuation ||
            !TryGetSetextHeadingUnderlineLevel(sourceLines[lineIndex].Text, out int level) ||
            level != 1) {
            return false;
        }

        for (int index = lineIndex - 1; index >= 0; index--) {
            var previous = sourceLines[index].Text;
            if (string.IsNullOrWhiteSpace(previous)) {
                return false;
            }

            if (sourceLines[lineIndex].IsQuoteContainerLine &&
                sourceLines[index].IsQuoteContainerLine) {
                return true;
            }

            var trimmed = previous.TrimStart();
            if (trimmed.StartsWith(">", StringComparison.Ordinal) ||
                TryGetUnorderedListMarkerInfo(previous, out _, out _, out _) ||
                TryGetOrderedListMarkerInfo(previous, out _, out _, out _, out _)) {
                return true;
            }
        }

        return false;
    }

    private static IReadOnlyList<MarkdownSyntaxNode> RemapNestedSyntaxNodes(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        IReadOnlyList<MarkdownSyntaxNode> syntaxChildren) {
        if (sourceLines == null || sourceLines.Count == 0 || syntaxChildren == null || syntaxChildren.Count == 0) {
            return syntaxChildren ?? Array.Empty<MarkdownSyntaxNode>();
        }

        var remapped = new List<MarkdownSyntaxNode>(syntaxChildren.Count);
        for (int i = 0; i < syntaxChildren.Count; i++) {
            remapped.Add(RemapNestedSyntaxNode(sourceLines, syntaxChildren[i]));
        }

        return remapped;
    }

    private static MarkdownSyntaxNode RemapNestedSyntaxNode(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        MarkdownSyntaxNode node) {
        var span = RemapNestedSourceSpan(sourceLines, node.SourceSpan);
        if (node.AssociatedObject is MarkdownObject markdownObject) {
            var attributeSourceText = MarkdownGenericAttributeSourceSpans.GetSourceText(markdownObject);
            var attributeSourceSpan = MarkdownGenericAttributeSourceSpans.GetSourceSpan(markdownObject);
            var remappedAttributeSourceSpan = IsSourceSpanAlreadyMappedToSourceLines(sourceLines, attributeSourceSpan)
                ? attributeSourceSpan
                : RemapNestedSourceSpan(sourceLines, attributeSourceSpan);
            if (!string.IsNullOrEmpty(attributeSourceText) && remappedAttributeSourceSpan.HasValue) {
                MarkdownGenericAttributeSourceSpans.Set(markdownObject, attributeSourceText, remappedAttributeSourceSpan);
            }
        }

        if (node.AssociatedObject is QuoteBlock quoteBlock) {
            quoteBlock.ReplaceMarkerSourceSpans(quoteBlock.MarkerSourceSpans
                .Select(marker => RemapNestedSourceSpan(sourceLines, marker) ?? marker)
                .ToArray());
        }

        if (node.AssociatedObject is ListItem listItem) {
            if (listItem.MarkerSourceSpan.HasValue) {
                listItem.MarkerSourceSpan = RemapNestedSourceSpan(sourceLines, listItem.MarkerSourceSpan) ?? listItem.MarkerSourceSpan;
            }

            if (listItem.TaskMarkerSourceSpan.HasValue) {
                listItem.TaskMarkerSourceSpan = RemapNestedSourceSpan(sourceLines, listItem.TaskMarkerSourceSpan) ?? listItem.TaskMarkerSourceSpan;
            }
        }

        if (node.AssociatedObject is TableBlock tableBlock) {
            RemapTableTokenSourceSpans(sourceLines, tableBlock);
        }

        if (node.AssociatedObject is DefinitionListDefinition definition) {
            RemapDefinitionListSidecarSourceSpans(sourceLines, definition);
        }

        if (node.AssociatedObject is HorizontalRuleBlock horizontalRuleBlock &&
            horizontalRuleBlock.MarkerSourceSpan.HasValue) {
            horizontalRuleBlock.MarkerSourceSpan = RemapNestedSourceSpan(sourceLines, horizontalRuleBlock.MarkerSourceSpan)
                ?? horizontalRuleBlock.MarkerSourceSpan;
        }

        IReadOnlyList<MarkdownSyntaxNode> children = node.Children;
        if (node.Children.Count > 0) {
            var remappedChildren = new List<MarkdownSyntaxNode>(node.Children.Count);
            for (int i = 0; i < node.Children.Count; i++) {
                remappedChildren.Add(RemapNestedSyntaxNode(sourceLines, node.Children[i]));
            }

            children = remappedChildren;
        }

        return new MarkdownSyntaxNode(
            node.Kind,
            span,
            node.Literal,
            children,
            node.AssociatedObject,
            node.CustomKind,
            node.Attributes,
            node.IsGenerated);
    }

    private static void SynchronizeOwnedSyntaxCaches(MarkdownSyntaxNode node) {
        ArgumentNullException.ThrowIfNull(node);

        switch (node.AssociatedObject) {
            case DefinitionListBlock definitionList:
                definitionList.SyntaxItems.Clear();
                for (int i = 0; i < node.Children.Count; i++) {
                    definitionList.SyntaxItems.Add(node.Children[i]);
                }
                break;

            case ListItem listItem:
                SynchronizeListItemSyntaxChildren(listItem, node.Children);
                break;

            case CodeBlock codeBlock:
                codeBlock.SetFenceTokenSourceSpans(
                    GetChildSourceSpan(node, MarkdownSyntaxKind.CodeFenceOpening),
                    GetChildSourceSpan(node, MarkdownSyntaxKind.CodeFenceInfo),
                    GetChildSourceSpan(node, MarkdownSyntaxKind.CodeContent),
                    GetChildSourceSpan(node, MarkdownSyntaxKind.CodeFenceClosing));
                break;

            case SemanticFencedBlock semanticFencedBlock:
                semanticFencedBlock.SetFenceTokenSourceSpans(
                    GetChildSourceSpan(node, MarkdownSyntaxKind.CodeFenceOpening),
                    GetChildSourceSpan(node, MarkdownSyntaxKind.CodeFenceInfo),
                    GetChildSourceSpan(node, MarkdownSyntaxKind.CodeContent),
                    GetChildSourceSpan(node, MarkdownSyntaxKind.CodeFenceClosing));
                break;

            case QuoteBlock quoteBlock:
                quoteBlock.SyntaxChildren = node.Children.Count > 0 ? node.Children : null;
                break;

            case DetailsBlock detailsBlock:
                detailsBlock.SyntaxChildren = GetDetailsBodySyntaxChildren(detailsBlock, node);
                break;

            case CustomContainerBlock customContainerBlock:
                customContainerBlock.SyntaxChildren = GetCustomContainerBodySyntaxChildren(node);
                customContainerBlock.OpeningFenceSourceSpan = GetChildSourceSpan(node, MarkdownSyntaxKind.CustomContainerOpeningFence);
                customContainerBlock.InfoSourceSpan = GetChildSourceSpan(node, MarkdownSyntaxKind.CustomContainerInfo);
                customContainerBlock.ClosingFenceSourceSpan = GetChildSourceSpan(node, MarkdownSyntaxKind.CustomContainerClosingFence);
                break;

            case TableCell tableCell:
                tableCell.SyntaxChildren = node.Children.Count > 0 ? node.Children : null;
                break;
        }

        for (int i = 0; i < node.Children.Count; i++) {
            SynchronizeOwnedSyntaxCaches(node.Children[i]);
        }
    }

    private static MarkdownSourceSpan? GetChildSourceSpan(MarkdownSyntaxNode node, MarkdownSyntaxKind kind) {
        for (int i = 0; i < node.Children.Count; i++) {
            if (node.Children[i].Kind == kind) {
                return node.Children[i].SourceSpan;
            }
        }

        return null;
    }

    private static void SynchronizeListItemSyntaxChildren(ListItem listItem, IReadOnlyList<MarkdownSyntaxNode> syntaxChildren) {
        listItem.SyntaxChildren.Clear();

        for (int i = 0; i < syntaxChildren.Count; i++) {
            listItem.SyntaxChildren.Add(syntaxChildren[i]);
        }
    }

    private static void RemapTableTokenSourceSpans(IReadOnlyList<MarkdownSourceLineSlice> sourceLines, TableBlock tableBlock) {
        if (tableBlock.AlignmentCellSources.Count > 0) {
            tableBlock.SetAlignmentCellSources(tableBlock.AlignmentCellSources
                .Select(source => new TableAlignmentCellSource(
                    source.Markdown,
                    RemapTableSidecarSourceSpan(sourceLines, source.SourceSpan)))
                .ToArray());
        }

        if (tableBlock.PipeSources.Count > 0) {
            tableBlock.SetPipeSources(tableBlock.PipeSources
                .Select(source => new TablePipeSource(
                    source.RowIndex,
                    source.ColumnIndex,
                    RemapTableSidecarSourceSpan(sourceLines, source.SourceSpan)))
                .ToArray());
        }
    }

    private static MarkdownSourceSpan RemapTableSidecarSourceSpan(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        MarkdownSourceSpan sourceSpan) =>
        RemapNestedSourceSpan(sourceLines, sourceSpan) ?? sourceSpan;

    private static void RemapDefinitionListSidecarSourceSpans(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        DefinitionListDefinition definition) {
        if (definition.BlankLineSourceSpans.Count > 0) {
            definition.ReplaceBlankLineSourceSpans(definition.BlankLineSourceSpans
                .Select(span => RemapNestedSidecarSourceSpan(sourceLines, span))
                .ToArray());
        }

        if (definition.ContinuationIndentSourceSpans.Count > 0) {
            definition.ReplaceContinuationIndentSourceSpans(definition.ContinuationIndentSourceSpans
                .Select(span => RemapNestedSidecarSourceSpan(sourceLines, span))
                .ToArray());
        }
    }

    private static MarkdownSourceSpan RemapNestedSidecarSourceSpan(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        MarkdownSourceSpan sourceSpan) =>
        IsSourceSpanAlreadyMappedToSourceLines(sourceLines, sourceSpan)
            ? sourceSpan
            : RemapNestedSourceSpan(sourceLines, sourceSpan) ?? sourceSpan;

    private static bool ShouldParseBlockGenericAttributes(MarkdownLoadOptions options, MarkdownReaderState? state) =>
        options?.GenericAttributes == true && state?.SuppressBlockGenericAttributes != true;

    private static bool ShouldParseParagraphGenericAttributes(MarkdownLoadOptions options, MarkdownReaderState? state, int startLineIndex) =>
        ShouldParseBlockGenericAttributes(options, state)
        && (state == null || !state.SuppressedParagraphGenericAttributeStartLines.Contains(startLineIndex));

    private static bool ShouldParseNestedStandaloneGenericAttributes(MarkdownLoadOptions options, MarkdownReaderState? state, int lineIndex) {
        if (options?.GenericAttributes != true) {
            return false;
        }

        if (state?.SuppressBlockGenericAttributes != true) {
            return true;
        }

        return state.QuoteContainerLines.Contains(lineIndex);
    }

    private static bool ShouldParseHeadingGenericAttributes(MarkdownLoadOptions options, MarkdownReaderState? state) =>
        ShouldParseBlockGenericAttributes(options, state) && state?.SuppressHeadingGenericAttributes != true;

    private static bool ShouldSuppressAutoIdentifierForLiteralHeadingGenericAttribute(
        string text,
        MarkdownLoadOptions options,
        MarkdownReaderState? state) =>
        options?.GenericAttributes == true
        && (state?.SuppressHeadingGenericAttributes == true
            || !MarkdownGenericAttributeParser.TryConsumeTrailingAttributeBlock(
            text,
            out _,
            out _,
            out _,
            out _,
            requireLeadingWhitespace: true))
        && MarkdownGenericAttributeParser.HasTrailingAttributeBlockSyntax(text, requireLeadingWhitespace: true);

    private static SuppressHeadingGenericAttributesScope SuppressHeadingGenericAttributesInListItems(MarkdownReaderState state) =>
        new SuppressHeadingGenericAttributesScope(state);

    private readonly struct SuppressHeadingGenericAttributesScope : System.IDisposable {
        private readonly MarkdownReaderState _state;
        private readonly bool _previousValue;

        internal SuppressHeadingGenericAttributesScope(MarkdownReaderState state) {
            _state = state;
            _previousValue = state.SuppressHeadingGenericAttributes;
            state.SuppressHeadingGenericAttributes = true;
        }

        public void Dispose() {
            _state.SuppressHeadingGenericAttributes = _previousValue;
        }
    }

    private static IReadOnlyList<MarkdownSyntaxNode>? GetDetailsBodySyntaxChildren(DetailsBlock detailsBlock, MarkdownSyntaxNode node) {
        if (node.Children.Count == 0) {
            return null;
        }

        var bodyChildren = new List<MarkdownSyntaxNode>();
        for (int i = 0; i < node.Children.Count; i++) {
            var child = node.Children[i];
            if (child.Kind == MarkdownSyntaxKind.DetailsOpeningTag ||
                child.Kind == MarkdownSyntaxKind.DetailsClosingTag ||
                child.AssociatedObject is SummaryBlock) {
                continue;
            }

            bodyChildren.Add(child);
        }

        if (bodyChildren.Count == 0) {
            return null;
        }

        return bodyChildren;
    }

    private static IReadOnlyList<MarkdownSyntaxNode>? GetCustomContainerBodySyntaxChildren(MarkdownSyntaxNode node) {
        if (node.Children.Count == 0) {
            return null;
        }

        var bodyChildren = new List<MarkdownSyntaxNode>();
        for (int i = 0; i < node.Children.Count; i++) {
            var child = node.Children[i];
            if (child.Kind == MarkdownSyntaxKind.CustomContainerOpeningFence ||
                child.Kind == MarkdownSyntaxKind.CustomContainerInfo ||
                child.Kind == MarkdownSyntaxKind.CustomContainerClosingFence) {
                continue;
            }

            bodyChildren.Add(child);
        }

        return bodyChildren.Count > 0 ? bodyChildren : null;
    }

    private static MarkdownSourceSpan? RemapNestedSourceSpan(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        MarkdownSourceSpan? span) {
        if (!span.HasValue) {
            return null;
        }

        var value = span.Value;
        int startIndex = value.StartLine - 1;
        int endIndex = value.EndLine - 1;
        if (startIndex < 0 || startIndex >= sourceLines.Count || endIndex < 0 || endIndex >= sourceLines.Count) {
            return value;
        }

        int startLine = sourceLines[startIndex].AbsoluteLine;
        int endLine = sourceLines[endIndex].AbsoluteLine;
        if (!value.StartColumn.HasValue || !value.EndColumn.HasValue) {
            return new MarkdownSourceSpan(startLine, endLine);
        }

        int startColumn = sourceLines[startIndex].StartColumn + value.StartColumn.Value - 1;
        int endColumn = sourceLines[endIndex].StartColumn + value.EndColumn.Value - 1;
        return new MarkdownSourceSpan(startLine, startColumn, endLine, endColumn);
    }

    private static bool IsSourceSpanAlreadyMappedToSourceLines(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        MarkdownSourceSpan? span) {
        if (!span.HasValue || sourceLines == null || sourceLines.Count == 0) {
            return false;
        }

        var value = span.Value;
        if (!TryFindSourceLine(sourceLines, value.StartLine, out var startLine) ||
            !TryFindSourceLine(sourceLines, value.EndLine, out var endLine)) {
            return false;
        }

        if (!value.StartColumn.HasValue || !value.EndColumn.HasValue) {
            return true;
        }

        return value.StartColumn.Value >= startLine.StartColumn
            && value.EndColumn.Value >= endLine.StartColumn;
    }

    private static bool TryFindSourceLine(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines,
        int absoluteLine,
        out MarkdownSourceLineSlice sourceLine) {
        for (int i = 0; i < sourceLines.Count; i++) {
            if (sourceLines[i].AbsoluteLine == absoluteLine) {
                sourceLine = sourceLines[i];
                return true;
            }
        }

        sourceLine = default;
        return false;
    }
}
