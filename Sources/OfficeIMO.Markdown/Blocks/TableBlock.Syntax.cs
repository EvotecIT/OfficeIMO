using System.Text;

namespace OfficeIMO.Markdown;

public sealed partial class TableBlock {
    private IReadOnlyList<IMarkdownBlock> BuildChildBlocks() {
        var blocks = new List<IMarkdownBlock>();
        var headerCells = HeaderCells;
        for (int i = 0; i < headerCells.Count; i++) {
            for (int j = 0; j < headerCells[i].ChildBlocks.Count; j++) {
                blocks.Add(headerCells[i].ChildBlocks[j]);
            }
        }

        var rowCells = RowCells;
        for (int rowIndex = 0; rowIndex < rowCells.Count; rowIndex++) {
            for (int cellIndex = 0; cellIndex < rowCells[rowIndex].Count; cellIndex++) {
                var cell = rowCells[rowIndex][cellIndex];
                for (int blockIndex = 0; blockIndex < cell.ChildBlocks.Count; blockIndex++) {
                    blocks.Add(cell.ChildBlocks[blockIndex]);
                }
            }
        }

        return blocks;
    }

    private void InvalidateRealizedCellCache() {
        _cachedHeaderCells = null;
        _cachedRowCells = null;
        _cachedHeaderRow = null;
        _cachedBodyRows = null;
        _cachedCellContentSignature = null;
        _cachedUsesStructuredCells = false;
        _cachedCellColumnCount = -1;
    }

    /// <summary>Gets the header row and the body rows with one check of the cell text, which hashes every cell.</summary>
    internal (TableRow? Header, IReadOnlyList<TableRow> Body) GetHeaderAndBodyRows() {
        if (_cachedBodyRows == null) {
            EnsureRealizedCells();
            _cachedBodyRows = CreateBodyRows(_cachedRowCells!);
            if (Headers.Count > 0) {
                _cachedHeaderRow ??= new TableRow(_cachedHeaderCells!, isHeader: true, rowIndex: -1);
            }
        }

        return (HeaderRow, _cachedBodyRows);
    }

    private TableRow? GetOrBuildHeaderRow() {
        if (Headers.Count == 0) {
            return null;
        }

        return _cachedHeaderRow ??= new TableRow(HeaderCells, isHeader: true, rowIndex: -1);
    }

    private IReadOnlyList<TableRow> GetOrBuildBodyRows() {
        // Binding the document creates the rows without writing their text.
        KeepRowTexts();
        return _cachedBodyRows ??= CreateBodyRows(RowCells);
    }

    private static IReadOnlyList<TableRow> CreateBodyRows(IReadOnlyList<IReadOnlyList<TableCell>> rowCells) {
        if (rowCells.Count == 0) {
            return Array.Empty<TableRow>();
        }

        var rows = new TableRow[rowCells.Count];
        for (int i = 0; i < rowCells.Count; i++) {
            rows[i] = new TableRow(rowCells[i], isHeader: false, rowIndex: i);
        }

        return rows;
    }

    /// <summary>Tells whether the text of a cell was changed since its content was parsed or built.</summary>
    internal ulong ComputeContentSignature() {
        ulong hash = MixSignature(17, (ulong)Headers.Count);
        for (int i = 0; i < Headers.Count; i++) hash = MixSignature(hash, HashText(Headers[i]));

        hash = MixSignature(hash, (ulong)Rows.Count);
        for (int rowIndex = 0; rowIndex < Rows.Count; rowIndex++) {
            var row = Rows[rowIndex];
            hash = MixSignature(hash, row == null ? ulong.MaxValue : (ulong)row.Count);
            if (row is TableCellTextRow cellTexts) {
                hash = MixSignature(hash, cellTexts.ContentId);
                continue;
            }

            for (int cellIndex = 0; row != null && cellIndex < row.Count; cellIndex++) hash = MixSignature(hash, HashText(row[cellIndex]));
        }

        return hash;
    }

    // Each text starts anew instead of from the one before it, so the processor can work on several at once.
    private static ulong HashText(string? text) {
        if (string.IsNullOrEmpty(text)) return 0;

        ulong hash = 17;
        ReadOnlySpan<char> rest = text.AsSpan();
        ReadOnlySpan<ulong> blocks = System.Runtime.InteropServices.MemoryMarshal.Cast<char, ulong>(rest);
        for (int i = 0; i < blocks.Length; i++) hash = MixSignature(hash, blocks[i]);

        // The last three characters at most, with the length above them, which also ends the cell.
        ulong last = (ulong)rest.Length;
        int tail = blocks.Length * 4;
        for (int i = 0; i < 3; i++) last = (last << 16) | (tail + i < rest.Length ? rest[tail + i] : '\0');
        return MixSignature(hash, last);
    }

    // Each step can be reversed, so a change in one value always changes the result.
    private static ulong MixSignature(ulong hash, ulong value) {
        hash = unchecked((hash ^ value) * 0x9E3779B97F4A7C15UL);
        return hash ^ (hash >> 32);
    }

    internal static bool TryConsumeBreakTag(string value, int index, out int consumed) {
        consumed = 0;
        int length = value.Length;
        if (index + 3 >= length) {
            return false;
        }

        if (value[index] != '<') return false;
        if (!IsSpecificLetter(value[index + 1], 'b')) return false;
        if (!IsSpecificLetter(value[index + 2], 'r')) return false;

        int position = index + 3;

        while (position < length && char.IsWhiteSpace(value[position])) {
            position++;
        }

        if (position < length && value[position] == '/') {
            position++;
            while (position < length && char.IsWhiteSpace(value[position])) {
                position++;
            }
        }

        if (position < length && value[position] == '>') {
            consumed = position - index + 1;
            return true;
        }

        return false;
    }

    internal static bool IsSpecificLetter(char value, char expected) {
        return char.ToLowerInvariant(value) == expected;
    }

    internal IReadOnlyList<MarkdownSyntaxNode> BuildSyntaxChildren(MarkdownSourceSpan? span) {
        if (!span.HasValue) {
            return Array.Empty<MarkdownSyntaxNode>();
        }

        var nodes = new List<MarkdownSyntaxNode>();
        int line = span.Value.StartLine;
        int columnCount = GetEffectiveColumnCount();
        var bodyRows = RowCells;
        var bodyRowOwners = BodyRows;

        if (Headers.Count > 0) {
            var headerCells = HeaderCells;
            var headerRow = HeaderRow;
            var headerChildren = BuildTableCellSyntaxChildren(
                PrepareRowCells(HeaderList.AsReadOnlyList(), columnCount),
                headerCells,
                new MarkdownSourceSpan(line, line));
            nodes.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.TableHeader,
                MarkdownBlockSyntaxBuilder.GetAggregateSpan(headerChildren) ?? new MarkdownSourceSpan(line, line),
                string.Join(" | ", Headers),
                headerChildren,
                headerRow));
            nodes.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.TableAlignmentRow,
                GetAlignmentRowSourceSpan(span, line + 1),
                BuildAlignmentRowLiteral(columnCount)));
            line += 2;
        }

        for (int i = 0; i < Rows.Count; i++) {
            if (line > span.Value.EndLine) {
                break;
            }

            var rowCells = i < bodyRows.Count ? bodyRows[i] : Array.Empty<TableCell>();
            var rowChildren = BuildTableCellSyntaxChildren(
                PrepareRowCells(Rows[i], columnCount),
                rowCells,
                new MarkdownSourceSpan(line, line));
            nodes.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.TableRow,
                MarkdownBlockSyntaxBuilder.GetAggregateSpan(rowChildren) ?? new MarkdownSourceSpan(line, line),
                string.Join(" | ", Rows[i]),
                rowChildren,
                i < bodyRowOwners.Count ? bodyRowOwners[i] : null));
            line++;
        }

        return nodes;
    }

    private MarkdownSourceSpan? GetAlignmentRowSourceSpan(MarkdownSourceSpan? tableSpan, int line) {
        if (AlignmentRowSourceSpan.HasValue) {
            return AlignmentRowSourceSpan;
        }

        if (!tableSpan.HasValue) {
            return null;
        }

        return new MarkdownSourceSpan(line, line);
    }

    private string BuildAlignmentRowLiteral(int columnCount) {
        if (columnCount <= 0) {
            return string.Empty;
        }

        var cells = new string[columnCount];
        for (int i = 0; i < columnCount; i++) {
            cells[i] = GetAlignment(i) switch {
                OfficeAlignment.Left => ":---",
                OfficeAlignment.Center => ":---:",
                OfficeAlignment.Right => "---:",
                _ => "---"
            };
        }

        return string.Join(" | ", cells);
    }

    private static IReadOnlyList<MarkdownSyntaxNode> BuildTableCellSyntaxChildren(
        IReadOnlyList<string> rawCells,
        IReadOnlyList<TableCell> structuredCells,
        MarkdownSourceSpan rowSpan) {
        int cellCount = Math.Max(rawCells?.Count ?? 0, structuredCells?.Count ?? 0);
        if (cellCount == 0) {
            return Array.Empty<MarkdownSyntaxNode>();
        }

        var nodes = new List<MarkdownSyntaxNode>(cellCount);
        for (int i = 0; i < cellCount; i++) {
            string literal = rawCells != null && i < rawCells.Count
                ? rawCells[i] ?? string.Empty
                : structuredCells != null && i < structuredCells.Count
                    ? structuredCells[i]?.Markdown ?? string.Empty
                    : string.Empty;
            var cellSpan = structuredCells != null && i < structuredCells.Count
                ? structuredCells[i]?.SourceSpan ?? rowSpan
                : rowSpan;

            IReadOnlyList<MarkdownSyntaxNode> children = structuredCells != null && i < structuredCells.Count && structuredCells[i] != null
                ? MarkdownBlockSyntaxBuilder.GetOwnedSyntaxChildrenOrBuild(structuredCells[i]!)
                : Array.Empty<MarkdownSyntaxNode>();

            nodes.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.TableCell,
                cellSpan,
                literal,
                children,
                structuredCells != null && i < structuredCells.Count ? structuredCells[i] : null));
        }

        return nodes;
    }

    IReadOnlyList<MarkdownSyntaxNode>? ISyntaxChildrenMarkdownBlock.ProvidedSyntaxChildren => null;

    IReadOnlyList<MarkdownSyntaxNode> IOwnedSyntaxChildrenMarkdownBlock.BuildOwnedSyntaxChildren() =>
        BuildSyntaxChildren(SourceSpan);

    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) {
        var children = SourceSpan.HasValue || !span.HasValue
            ? MarkdownBlockSyntaxBuilder.GetOwnedSyntaxChildrenOrBuild(this)
            : BuildSyntaxChildren(span);

        return new MarkdownSyntaxNode(
            MarkdownSyntaxKind.Table,
            span,
            ((IMarkdownBlock)this).RenderMarkdown(),
            children,
            this);
    }
}
