namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    internal sealed class OrderedListParser : MarkdownSourceLinesBlockParser {
        private static bool TryStripTaskMarker(string? content, MarkdownLoadOptions options, out bool isTask, out bool done, out string stripped) {
            isTask = false;
            done = false;
            stripped = content ?? string.Empty;
            if (string.IsNullOrEmpty(stripped) || !options.TaskLists) return false;

            if (TryStripTaskListMarker(stripped, out done, out stripped)) {
                isTask = true;
                return true;
            }

            return false;
        }

        public override bool TryParse(MarkdownSourceLines lines, ref int i, MarkdownLoadOptions options, MarkdownDocument doc, MarkdownReaderState state) {
            if (!options.OrderedLists) return false;
            var firstLine = lines.GetSpan(i);
            if (!IsOrderedListLine(firstLine, options, out int lvl0Abs, out int startNum, out var firstContent, out var firstMarkerStyle)) return false;
            if (!TryGetOrderedListMarkerInfo(firstLine, options, out int firstMarkerIndent, out _, out _, out char firstDelimiter, out _)) return false;
            if (options.StrictListIndentation && firstMarkerIndent - state.ListMarkerIndentOffset > 3) return false;
            using var headingAttributeScope = SuppressHeadingGenericAttributesInListItems(state);
            var ol = new OrderedListBlock {
                Start = startNum,
                MarkerStyle = firstMarkerStyle,
                MarkerDelimiter = firstDelimiter
            };
            var continuationIndentsByLevel = options.StrictListIndentation ? new List<int>() : null;
            int firstContinuationIndent = GetListContinuationIndent(firstLine, options);
            int firstStartColumn;

            int j = i + 1;
            bool firstIsTask = TryStripTaskMarker(firstContent, options, out _, out bool firstDone, out var strippedFirst);
            if (!firstIsTask && TryGetIndentedCodeListLead(firstLine, options, out int codeLeadIndent, out string codeLeadContent, out int codeLeadStartColumn)) {
                firstContinuationIndent = codeLeadIndent;
                strippedFirst = codeLeadContent;
                firstStartColumn = codeLeadStartColumn;
            } else {
                firstStartColumn = GetListLeadContentStartColumn(firstLine, options, firstIsTask);
            }
            List<MarkdownSourceLineSlice>? firstSourceLines = state.IsListBoundaryProbe || !state.CaptureSyntaxTree
                ? null
                : new List<MarkdownSourceLineSlice>();
            List<string> firstLines = null!;
            ListItem first;
            if (!state.CaptureSyntaxTree
                && IsImmediateListLeadBoundary(lines, j, firstContinuationIndent, options, breakOnAnyOrderedListLine: true, state)
                && TryCreateSingleLineListItem(strippedFirst, firstIsTask, firstDone, options, state, state.SourceLineOffset + i + 1, firstStartColumn, out var singleFirst)) {
                first = singleFirst;
            } else {
                firstLines = ConsumeListLeadLines(
                    lines,
                    ref j,
                    firstContinuationIndent,
                    strippedFirst,
                    options,
                    breakOnAnyOrderedListLine: true,
                    ref firstSourceLines,
                    initialLineIndex: i,
                    initialStartColumn: firstStartColumn,
                    state);
                first = CreateListItemFromLeadLines(firstLines, firstIsTask, firstDone, options, state, i, firstSourceLines);
            }
            first.Level = 0;
            if (!state.IsListBoundaryProbe) {
                SetListItemMarkerSourceSpans(first, firstLine, i, firstIsTask, options, state);
            }
            if (continuationIndentsByLevel != null) {
                TrackListItemContinuationIndent(continuationIndentsByLevel, first.Level, firstContinuationIndent);
            }
            if (!state.IsListBoundaryProbe && state.CaptureSyntaxTree) {
                AddListItemLeadSyntaxNodes(first, firstLines, i, options, state, firstSourceLines);
            }
            ol.ItemList.Add(first);

            ConsumeNestedBlocksForListItem(lines, ref j, lvl0Abs, firstContinuationIndent, options, state, first, allowNestedOrdered: true, allowNestedUnordered: true);

            while (j < lines.Length) {
                bool separatedByBlankLine = false;
                int itemStart = j;
                while (itemStart < lines.Length && lines.IsBlank(itemStart)) {
                    separatedByBlankLine = true;
                    itemStart++;
                }

                if (itemStart >= lines.Length
                    || !lines.MayStartListItem(itemStart)) {
                    break;
                }

                var line = lines.GetSpan(itemStart);
                if (!IsOrderedListLine(line, options, out var lvlAbs, out _, out var content, out var markerStyle)
                    || lvlAbs < lvl0Abs
                    || !TryGetOrderedListMarkerInfo(line, options, out int markerIndent, out _, out _, out char delimiter, out _)
                    || (options.StrictListIndentation && markerIndent - firstMarkerIndent > 3)
                    || delimiter != firstDelimiter
                    || markerStyle != firstMarkerStyle) {
                    break;
                }

                if (separatedByBlankLine) {
                    first.ForceLoose = true;
                }

                int continuationIndent = GetListContinuationIndent(line, options);
                int next = itemStart + 1;
                bool isTask = TryStripTaskMarker(content, options, out _, out bool done, out var stripped);
                int startColumn;
                if (!isTask && TryGetIndentedCodeListLead(line, options, out int itemCodeLeadIndent, out string itemCodeLeadContent, out int itemCodeLeadStartColumn)) {
                    continuationIndent = itemCodeLeadIndent;
                    stripped = itemCodeLeadContent;
                    startColumn = itemCodeLeadStartColumn;
                } else {
                    startColumn = GetListLeadContentStartColumn(line, options, isTask);
                }
                List<MarkdownSourceLineSlice>? itemSourceLines = state.IsListBoundaryProbe || !state.CaptureSyntaxTree
                    ? null
                    : new List<MarkdownSourceLineSlice>();
                List<string> itemLines = null!;
                ListItem li;
                if (!state.CaptureSyntaxTree
                    && IsImmediateListLeadBoundary(lines, next, continuationIndent, options, breakOnAnyOrderedListLine: true, state)
                    && TryCreateSingleLineListItem(stripped, isTask, done, options, state, state.SourceLineOffset + itemStart + 1, startColumn, out var singleItem)) {
                    li = singleItem;
                } else {
                    itemLines = ConsumeListLeadLines(
                        lines,
                        ref next,
                        continuationIndent,
                        stripped,
                        options,
                        breakOnAnyOrderedListLine: true,
                        ref itemSourceLines,
                        initialLineIndex: itemStart,
                        initialStartColumn: startColumn,
                        state);
                    li = CreateListItemFromLeadLines(itemLines, isTask, done, options, state, itemStart, itemSourceLines);
                }
                li.Level = continuationIndentsByLevel != null
                    ? GetRelativeListItemLevel(continuationIndentsByLevel, line)
                    : lvlAbs - lvl0Abs;
                if (!state.IsListBoundaryProbe) {
                    SetListItemMarkerSourceSpans(li, line, itemStart, isTask, options, state);
                }
                if (separatedByBlankLine) {
                    li.ForceLoose = true;
                }
                if (continuationIndentsByLevel != null) {
                    TrackListItemContinuationIndent(continuationIndentsByLevel, li.Level, continuationIndent);
                }
                if (!state.IsListBoundaryProbe && state.CaptureSyntaxTree) {
                    AddListItemLeadSyntaxNodes(li, itemLines, itemStart, options, state, itemSourceLines);
                }
                ol.ItemList.Add(li);
                j = next;

                ConsumeNestedBlocksForListItem(lines, ref j, lvlAbs, continuationIndent, options, state, li, allowNestedOrdered: true, allowNestedUnordered: true);
            }
            if (state.IsListBoundaryProbe || !state.CaptureSyntaxTree) {
                doc.AddWithoutObjectTreeBinding(ol);
            } else {
                doc.Add(ol);
            }
            i = j;
            return true;
        }
    }
}
