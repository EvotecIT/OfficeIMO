namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private static bool TryUpdateQuotedFencePreScanState(string line, ref bool inFence, ref char fenceChar, ref int fenceLen) {
        if (!TryGetQuotedPreScanMarkerIndex(line, out int markerIndex)) {
            if (inFence && !string.IsNullOrWhiteSpace(line)) {
                inFence = false;
            }

            return false;
        }

        // A fence opens or closes only with '`' or '~' first in the quoted content. Other quoted
        // lines are answered without copying their content.
        int contentStart = markerIndex + 1;
        while (contentStart < line.Length && line[contentStart] is ' ' or '\t') {
            contentStart++;
        }

        if (contentStart >= line.Length || (line[contentStart] != '`' && line[contentStart] != '~')) {
            return inFence;
        }

        string content = StripSingleQuoteMarker(line);

        if (!inFence) {
            if (IsCodeFenceOpen(content, out _, out fenceChar, out fenceLen)) {
                inFence = true;
                return true;
            }

            return false;
        }

        if (IsCodeFenceClose(content, fenceChar, fenceLen)) {
            inFence = false;
        }

        return true;
    }

    private static bool TryParseQuotedReferenceLinkDefinition(
        MarkdownSourceLines lines,
        int index,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        out MarkdownReferenceLinkDefinition definition,
        out int consumedLines) {
        definition = null!;
        consumedLines = 0;

        if (lines == null || index < 0 || index >= lines.Length) {
            return false;
        }

        if (!TryStripQuotedPreScanLine(lines[index], out var indexedContent, out var indexedContentStartColumn)) {
            return false;
        }

        var strippedLines = new string[lines.Length];
        var contentStartColumns = new int[lines.Length];
        for (int i = Math.Max(0, index - 1); i < lines.Length; i++) {
            if (i == index) {
                strippedLines[i] = indexedContent;
                contentStartColumns[i] = indexedContentStartColumn;
                continue;
            }

            if (TryStripQuotedPreScanLine(lines[i], out var content, out var contentStartColumn)) {
                strippedLines[i] = content;
                contentStartColumns[i] = contentStartColumn;
                continue;
            }

            strippedLines[i] = string.Empty;
        }

        if (contentStartColumns[index] == 0) {
            return false;
        }

        if (HasOpenQuotedParagraphBeforeReference(strippedLines, contentStartColumns, index, options)
            && !CanReferenceDefinitionResolveOpenShortcutParagraph(strippedLines, index)) {
            return false;
        }

        return TryParseContainedReferenceLinkDefinition(strippedLines, contentStartColumns, index, options, state, out definition, out consumedLines);
    }

    // A definition that starts on the line of a list marker and ends there.
    private static bool TryParseListItemReferenceLinkDefinition(
        MarkdownSourceLines lines,
        int index,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        out MarkdownReferenceLinkDefinition definition) {
        definition = null!;
        if (!lines.MayStartListItem(index)) {
            return false;
        }

        ReadOnlySpan<char> content = lines[index].AsSpan();
        int contentStartColumn = 1;
        while (TryGetRawListItemContentStartIndex(content, out int contentStart, options)) {
            contentStartColumn += GetColumnsBefore(content, contentStart);
            content = content.Slice(contentStart);
        }

        if (contentStartColumn == 1 || content.IsEmpty || content[0] != '[') {
            return false;
        }

        var strippedLines = new string[index + 1];
        var contentStartColumns = new int[index + 1];
        strippedLines[index] = content.ToString();
        contentStartColumns[index] = contentStartColumn;
        return TryParseContainedReferenceLinkDefinition(strippedLines, contentStartColumns, index, options, state, out definition, out _);
    }

    private static bool TryParseContainedReferenceLinkDefinition(
        string[] strippedLines,
        int[] contentStartColumns,
        int index,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        out MarkdownReferenceLinkDefinition definition,
        out int consumedLines) {
        definition = null!;
        if (!TryParseReferenceLinkDefinition(
            strippedLines,
            index,
            options,
            state: null,
            out var label,
            out var url,
            out var title,
            out consumedLines,
            out var labelSpan,
            out var urlSpan,
            out var titleSpan,
            out var openingMarkerSpan,
            out var separatorMarkerSpan)) {
            return false;
        }

        for (int i = index; i < index + consumedLines && i < contentStartColumns.Length; i++) {
            if (!string.IsNullOrWhiteSpace(strippedLines[i]) && contentStartColumns[i] == 0) {
                return false;
            }
        }

        var resolved = ResolveUrl(url, options);
        if (resolved == null) {
            return false;
        }

        var sourceSpan = CreateLineSpan(
            state,
            state.SourceLineOffset + index + 1,
            state.SourceLineOffset + index + consumedLines);

        definition = new MarkdownReferenceLinkDefinition(
            label,
            resolved,
            title,
            sourceSpan,
            RemapQuotedReferenceSourceSpan(labelSpan, contentStartColumns, state),
            RemapQuotedReferenceSourceSpan(urlSpan, contentStartColumns, state),
            RemapQuotedReferenceSourceSpan(titleSpan, contentStartColumns, state),
            RemapQuotedReferenceSourceSpan(openingMarkerSpan, contentStartColumns, state),
            RemapQuotedReferenceSourceSpan(separatorMarkerSpan, contentStartColumns, state));
        return true;
    }

    private static bool HasOpenQuotedParagraphBeforeReference(
        string[] strippedLines,
        int[] contentStartColumns,
        int index,
        MarkdownLoadOptions options) {
        if (strippedLines == null || contentStartColumns == null || index <= 0) {
            return false;
        }

        int previousIndex = index - 1;
        if (previousIndex >= contentStartColumns.Length || contentStartColumns[previousIndex] == 0) {
            return false;
        }

        return !string.IsNullOrWhiteSpace(strippedLines[previousIndex])
               && IsReferenceDefinitionParagraphContinuationLine(strippedLines, previousIndex, options);
    }

    private static bool TryGetQuotedPreScanMarkerIndex(string line, out int markerIndex) {
        markerIndex = 0;
        if (string.IsNullOrEmpty(line) || CountLeadingIndentColumns(line) > 3) {
            return false;
        }

        while (markerIndex < line.Length && char.IsWhiteSpace(line[markerIndex])) {
            markerIndex++;
        }

        return markerIndex < line.Length && line[markerIndex] == '>';
    }

    private static bool TryStripQuotedPreScanLine(string line, out string content, out int contentStartColumn) {
        content = string.Empty;
        contentStartColumn = 0;

        if (string.IsNullOrEmpty(line)) {
            return false;
        }

        if (CountLeadingIndentColumns(line) > 3) {
            return false;
        }

        var markerIndex = 0;
        while (markerIndex < line.Length && char.IsWhiteSpace(line[markerIndex])) {
            markerIndex++;
        }

        if (markerIndex == line.Length || line[markerIndex] != '>') {
            return false;
        }

        content = StripSingleQuoteMarker(line);
        contentStartColumn = GetQuoteContentStartColumn(line);
        return true;
    }

    private static MarkdownSourceSpan? RemapQuotedReferenceSourceSpan(
        MarkdownSourceSpan? span,
        int[] contentStartColumns,
        MarkdownReaderState state) {
        if (!span.HasValue) {
            return null;
        }

        var value = span.Value;
        int startIndex = value.StartLine - 1;
        int endIndex = value.EndLine - 1;
        if (startIndex < 0 || startIndex >= contentStartColumns.Length ||
            endIndex < 0 || endIndex >= contentStartColumns.Length ||
            contentStartColumns[startIndex] == 0 ||
            contentStartColumns[endIndex] == 0) {
            return null;
        }

        int startLine = state.SourceLineOffset + value.StartLine;
        int endLine = state.SourceLineOffset + value.EndLine;
        if (!value.StartColumn.HasValue || !value.EndColumn.HasValue) {
            return CreateLineSpan(state, startLine, endLine);
        }

        int startColumn = contentStartColumns[startIndex] + value.StartColumn.Value - 1;
        int endColumn = contentStartColumns[endIndex] + value.EndColumn.Value - 1;
        return CreateSpan(state, startLine, startColumn, endLine, endColumn);
    }
}
