namespace OfficeIMO.Reader;

internal static partial class ReaderHierarchicalChunker {
    // Change the splitting policy only when the structured rows can be mapped to exact Markdown spans.
    private static bool TrySplitTableRows(
        ReaderChunk source, int inputIndex, string content, string prefix, string? context, ChunkingState state) {
        ReaderTable table = source.Tables![0];
        if (table.Rows.Count == 0 || table.Truncated) return false;

        CancellationToken token = state.CancellationToken;
        if (!CouldMatchMarkdown(table, content.Length, token)) return false;
        string markdown = table.ToMarkdownTable(token);
        if (!TryFindTableRows(content, markdown, table.Rows.Count, out int tableStart, out int[] rowBoundaries)) return false;

        int maximumTokens = state.Options.MaxTokens;
        int remainingChunks = state.Options.MaxOutputChunks - state.Chunks.Count;
        var segments = new List<(int FirstRow, int EndRow, string Prefix)>();
        string header = content.Substring(tableStart, rowBoundaries[0] - tableStart);
        string continuationPrefix = prefix + header;
        bool omittedContext = false;
        int first = 0;
        while (first < table.Rows.Count && segments.Count < remainingChunks) {
            token.ThrowIfCancellationRequested();
            int segmentStart = first == 0 ? 0 : rowBoundaries[first];
            string currentPrefix = first == 0 ? prefix : continuationPrefix;
            int end = FindTableSegmentEnd(content, segmentStart, first, rowBoundaries, currentPrefix, state);
            if (end == first && prefix.Length > 0) {
                currentPrefix = first == 0 ? string.Empty : header;
                end = FindTableSegmentEnd(content, segmentStart, first, rowBoundaries, currentPrefix, state);
                omittedContext |= end > first;
            }
            if (end == first) {
                state.AddDiagnostic("hierarchical-table-row-too-large",
                    $"A table row and its header could not fit within {maximumTokens} tokens. The source used ordinary text splitting.");
                return false;
            }
            segments.Add((first, end, currentPrefix));
            first = end;
        }

        if (omittedContext) {
            state.AddDiagnostic("hierarchical-context-omitted",
                "Hierarchy context left no room for a complete table row and was retained only as segment metadata.");
        }
        for (int index = 0; index < segments.Count; index++) {
            token.ThrowIfCancellationRequested();
            var segment = segments[index];
            ReaderTable slice = SliceTableRows(table, segment.FirstRow, segment.EndRow);
            EmitSegment(source, inputIndex, true, content, segment.Prefix, context, index,
                index == 0 ? 0 : rowBoundaries[segment.FirstRow], rowBoundaries[segment.EndRow], 0, state,
                new TableFragment(slice, segment.FirstRow));
        }
        if (first < table.Rows.Count) {
            state.OutputLimitReached = true;
            state.AddLimitDiagnostic("hierarchical-output-chunk-limit", state.Options.MaxOutputChunks, "output chunks");
        }
        return true;
    }

    private static bool CouldMatchMarkdown(ReaderTable table, int sourceLength, CancellationToken token) {
        long rowCount = table.Rows.Count;
        if (rowCount + 2 > sourceLength) return false;

        int columnCount = table.Columns.Count;
        long remainingCellCharacters = sourceLength;
        if (!Fits(table.Columns)) return false;
        foreach (IReadOnlyList<string> row in table.Rows) {
            if (row != null && !Fits(row)) return false;
        }

        // Every emitted cell adds at least three delimiter/spacing characters, including padded sparse cells.
        return (rowCount + 1) * columnCount <= remainingCellCharacters / 3;

        bool Fits(IReadOnlyList<string> cells) {
            token.ThrowIfCancellationRequested();
            columnCount = Math.Max(columnCount, cells.Count);
            if ((rowCount + 1) * columnCount > remainingCellCharacters / 3) return false;
            for (int index = 0; index < cells.Count; index++) {
                token.ThrowIfCancellationRequested();
                remainingCellCharacters -= cells[index]?.Length ?? 0;
                if (remainingCellCharacters < 0) return false;
            }
            return true;
        }
    }

    private static bool TryFindTableRows(string content, string markdown, int rows, out int start, out int[] rowBoundaries) {
        start = 0;
        rowBoundaries = Array.Empty<int>();
        if (markdown.Length == 0) return false;

        int end = content.Length;
        while (end > 0 && char.IsWhiteSpace(content[end - 1])) end--;
        start = end - markdown.Length;
        if (start < 0 || (start > 0 && content[start - 1] != '\n') ||
            string.CompareOrdinal(content, start, markdown, 0, markdown.Length) != 0) return false;

        if (start > 0) {
            // An optional single Markdown heading belongs to the table. Other preceding prose keeps ordinary splitting.
            string title = content.Substring(0, start).Trim();
            if (title.Length > 0 && (title[0] != '#' || title.IndexOf('\n') >= 0)) return false;
        }

        int headerEnd = content.IndexOf('\n', start);
        if (headerEnd < 0) return false;
        int delimiterEnd = content.IndexOf('\n', headerEnd + 1);
        if (delimiterEnd < 0) return false;

        var boundaries = new int[rows + 1];
        boundaries[0] = delimiterEnd + 1;
        for (int index = 1; index < rows; index++) {
            int boundary = content.IndexOf('\n', boundaries[index - 1]);
            if (boundary < 0 || boundary >= end) return false;
            boundaries[index] = boundary + 1;
        }
        boundaries[rows] = content.Length;
        rowBoundaries = boundaries;
        return true;
    }

    private static int FindTableSegmentEnd(
        string content, int start, int firstRow, int[] boundaries, string prefix, ChunkingState state) {
        int lastRow = boundaries.Length - 1;
        int best = firstRow;
        int probe = firstRow + 1;
        // Bound the fit near this segment so string tokenizers avoid scanning every row prefix.
        while (Fits(probe)) {
            best = probe;
            if (best == lastRow) return best;
            probe = firstRow + (int)Math.Min(lastRow - firstRow, (long)(probe - firstRow) * 2);
        }
        int high = probe - 1;
        while (best < high) {
            int middle = best + 1 + (high - best - 1) / 2;
            if (Fits(middle)) best = middle;
            else high = middle - 1;
        }
        return best;

        bool Fits(int row) {
            state.CancellationToken.ThrowIfCancellationRequested();
            int tokens = CountOutputTokens(state.Options.TokenCounter, prefix, content, start, boundaries[row]);
            state.CancellationToken.ThrowIfCancellationRequested();
            return tokens <= state.Options.MaxTokens;
        }
    }

    private static ReaderTable SliceTableRows(ReaderTable source, int start, int end) {
        int count = end - start;
        var rows = new IReadOnlyList<string>[count];
        for (int index = 0; index < count; index++) rows[index] = source.Rows[start + index];
        return new ReaderTable {
            Title = source.Title,
            Kind = source.Kind,
            CallId = source.CallId,
            Summary = source.Summary,
            Location = source.Location == null ? null : CloneLocation(source.Location),
            Columns = source.Columns,
            GeneratedColumns = source.GeneratedColumns,
            ColumnProfiles = source.ColumnProfiles.Count == 0
                ? Array.Empty<ReaderTableColumnProfile>()
                : ReaderTableProfiler.CreateProfiles(source.Columns, rows),
            Diagnostics = source.Diagnostics,
            Rows = rows,
            MergedCells = ReaderTableMergedCells.Slice(source.MergedCells, start, end),
            TotalRowCount = count
        };
    }

    private sealed class TableFragment {
        internal TableFragment(ReaderTable table, int rowOffset) {
            Table = table;
            RowOffset = rowOffset;
        }

        internal ReaderTable Table { get; }
        internal int RowOffset { get; }
    }
}
