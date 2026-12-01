using System.Globalization;
using System.Text;

namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    /// <summary>
    /// Determines whether a line is likely to be part of a markdown table. The logic follows
    /// CommonMark's relaxed table rules: when both outer pipes are present a single column is
    /// permitted, otherwise at least two pipe-separated cells are required so that plain
    /// paragraphs containing a single <c>|</c> are not mis-classified as tables.
    /// </summary>
    private static bool LooksLikeTableRow(string line) {
        if (string.IsNullOrWhiteSpace(line)) return false;
        if (!TryAnalyzeTableRow(line, requireAlignmentCells: false, out int cellCount, out bool hasLeadingPipe, out bool hasTrailingPipe)) {
            return false;
        }
        bool hasOuterPipes = hasLeadingPipe && hasTrailingPipe;

        if (!hasOuterPipes && cellCount < 2) return false;

        return true;
    }

    private static bool LooksLikeTableRow(MarkdownSourceLines lines, int index) =>
        TryAnalyzeTableRow(lines, index, requireAlignmentCells: false, out int cellCount, out bool hasLeadingPipe, out bool hasTrailingPipe)
        && ((hasLeadingPipe && hasTrailingPipe) || cellCount >= 2);

    private static bool IsAlignmentRow(MarkdownSourceLines lines, int index) =>
        TryAnalyzeTableRow(lines, index, requireAlignmentCells: true, out _, out _, out _);

    private static bool StartsTable(MarkdownSourceLines lines, int index, MarkdownLoadOptions options, MarkdownReaderState? state = null) =>
        options?.Tables == true &&
        TryGetTableExtent(
            lines,
            index,
            out _,
            out _,
            allowHeaderlessTables: options.AllowHeaderlessTables,
            options: options,
            allowMismatchedAlignmentCells: state?.IsMarkdigDefinitionListBody == true);

    private static bool TryGetTableExtent(
        MarkdownSourceLines lines,
        int start,
        out int end,
        out bool hasOuterPipes,
        bool allowSingleRowHeaderless = false,
        bool allowHeaderlessTables = true,
        MarkdownLoadOptions? options = null,
        bool allowMismatchedAlignmentCells = false) {
        end = start;
        hasOuterPipes = false;
        options ??= new MarkdownLoadOptions();
        if (lines is null || start < 0 || start >= lines.Length) return false;
        if (!LooksLikeTableRow(lines, start)) return false;
        if (IsAlignmentRow(lines, start)) return false;

        var firstTrimmed = lines[start].Trim();
        if (firstTrimmed.Length == 0) return false;

        bool hasLeadingPipe = firstTrimmed[0] == '|';
        bool hasTrailingPipe = firstTrimmed[firstTrimmed.Length - 1] == '|';
        hasOuterPipes = hasLeadingPipe && hasTrailingPipe;

        int j = start + 1;
        bool sawAlignmentRow = false;
        if (j < lines.Length && IsAlignmentRow(lines, j)) {
            sawAlignmentRow = true;
            TryAnalyzeTableRow(lines, start, requireAlignmentCells: false, out int headerCellCount, out _, out _);
            TryAnalyzeTableRow(lines, j, requireAlignmentCells: true, out int alignmentCellCount, out _, out _);
            if (!allowMismatchedAlignmentCells && headerCellCount != alignmentCellCount) {
                return false;
            }

            j++;
        }

        if (!sawAlignmentRow) {
            if (!allowHeaderlessTables && !allowSingleRowHeaderless) {
                return false;
            }

            // Headerless tables are easy to mis-detect (any two lines with pipes). To reduce false positives,
            // require explicit outer pipes on every row and at least two rows.
            if (!hasOuterPipes) return false;

            if (j >= lines.Length) {
                if (allowSingleRowHeaderless) {
                    end = start;
                    return true;
                }

                return false;
            }

            // Require the 2nd row to also have outer pipes, otherwise treat the first row as a paragraph line.
            var second = (lines[j] ?? string.Empty).Trim();
            if (second.Length == 0) {
                if (allowSingleRowHeaderless) {
                    end = start;
                    return true;
                }

                return false;
            }

            if (!(second.Length > 0 && second[0] == '|' && second[second.Length - 1] == '|')) return false;

            while (j < lines.Length) {
                var t = (lines[j] ?? string.Empty).Trim();
                if (t.Length == 0) break;
                if (!LooksLikeTableRow(t)) break;
                if (!(t[0] == '|' && t[t.Length - 1] == '|')) break;
                j++;
            }
        } else {
            while (j < lines.Length) {
                if (IsStandaloneTableGenericAttributeLine(lines[j], options)) {
                    return false;
                }

                if (!LooksLikeTableBodyRow(lines, j, options)) {
                    break;
                }

                j++;
            }
        }

        end = j - 1;
        return true;
    }

    private static TableBlock ParseTable(MarkdownSourceLines lines, int start, int end, MarkdownLoadOptions options, MarkdownReaderState state) {
        int headerLine = state.SourceLineOffset + start + 1;
        var cells0 = SplitTableRowWithSourceInfo(lines[start], headerLine, state);
        var table = new TableBlock();
        List<TablePipeSource>? pipeSources = state.CaptureSyntaxTree ? new List<TablePipeSource>() : null;
        List<TableCellSourceFragment> headerCells;
        var bodyRows = new List<List<TableCellSourceFragment>>();
        if (start + 1 <= end && IsAlignmentRow(lines, start + 1)) {
            headerCells = cells0;
            pipeSources?.AddRange(FindTablePipeSources(lines[start], headerLine, state, rowIndex: -1));
            table.UseHeaderColumnCountForRendering = true;
            var alignmentLine = state.SourceLineOffset + start + 2;
            pipeSources?.AddRange(FindTablePipeSources(lines[start + 1], alignmentLine, state, rowIndex: -2));
            if (state.CaptureSyntaxTree) {
                table.SetAlignmentRowSourceSpan(CreateLineSpan(state, alignmentLine, alignmentLine));
            }
            var alignmentCells = SplitTableRowWithSourceInfo(lines[start + 1], alignmentLine, state);
            if (state.CaptureSyntaxTree) {
                table.SetAlignmentCellSources(alignmentCells
                    .Select(cell => new TableAlignmentCellSource(cell.Markdown, cell.SourceSpan))
                    .ToArray());
            }
            for (int i = 0; i < alignmentCells.Count; i++) table.Alignments.Add(ParseAlignmentCell(alignmentCells[i].Text));
            for (int i = start + 2; i <= end; i++) {
                int absoluteLine = state.SourceLineOffset + i + 1;
                pipeSources?.AddRange(FindTablePipeSources(lines[i], absoluteLine, state, rowIndex: i - start - 2));
                var row = SplitTableRowWithSourceInfo(lines[i], absoluteLine, state);
                bodyRows.Add(row);
            }
        } else {
            headerCells = new List<TableCellSourceFragment>();
            for (int i = start; i <= end; i++) {
                int absoluteLine = state.SourceLineOffset + i + 1;
                pipeSources?.AddRange(FindTablePipeSources(lines[i], absoluteLine, state, rowIndex: i - start));
                var row = SplitTableRowWithSourceInfo(lines[i], absoluteLine, state);
                bodyRows.Add(row);
            }
        }

        if (state.CaptureSyntaxTree) {
            table.SetPipeSources(pipeSources);
        }

        ApplyGenericAttributesToTable(table, headerCells, bodyRows, options, state);

        for (int cellIndex = 0; cellIndex < headerCells.Count; cellIndex++) {
            table.Headers.Add(headerCells[cellIndex].Text);
        }

        for (int i = 0; i < bodyRows.Count; i++) {
            var sourceRow = bodyRows[i];
            var row = new string[sourceRow.Count];
            for (int cellIndex = 0; cellIndex < sourceRow.Count; cellIndex++) {
                row[cellIndex] = sourceRow[cellIndex].Text;
            }
            table.Rows.Add(row);
        }

        if (!state.BuildTableCellModels) {
            return table;
        }

        var inlineOptions = GetSharedOptionsWithoutFrontMatter(options, state);
        var inlineState = CloneState(state);
        table.InlineRenderOptions = inlineOptions;
        table.InlineRenderState = inlineState;
        var parsedHeaders = ParseTableInlineCells(headerCells, inlineOptions, inlineState);
        var parsedRows = ParseTableInlineRows(bodyRows, inlineOptions, inlineState);
        int contentSignature = table.ComputeContentSignature();
        table.SetParsedCells(parsedHeaders, parsedRows, contentSignature);
        table.SetOwnedStructuredCells(
            BuildTableCells(headerCells, parsedHeaders, inlineOptions, inlineState),
            BuildTableRows(bodyRows, parsedRows, inlineOptions, inlineState),
            contentSignature);
        return table;
    }

    private static void ApplyGenericAttributesToTable(
        TableBlock table,
        List<TableCellSourceFragment> headerCells,
        List<List<TableCellSourceFragment>> bodyRows,
        MarkdownLoadOptions options,
        MarkdownReaderState state) {
        if (table == null || options?.GenericAttributes != true) {
            return;
        }

        for (int i = 0; i < headerCells.Count; i++) {
            TryConsumeGenericAttributesFromTableCell(table, headerCells, i, state);
        }

        for (int rowIndex = 0; rowIndex < bodyRows.Count; rowIndex++) {
            var row = bodyRows[rowIndex];
            for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                TryConsumeGenericAttributesFromTableCell(table, row, cellIndex, state);
            }
        }
    }

    private static void TryConsumeGenericAttributesFromTableCell(
        TableBlock table,
        List<TableCellSourceFragment> cells,
        int index,
        MarkdownReaderState state) {
        if (cells == null || index < 0 || index >= cells.Count) {
            return;
        }

        var cell = cells[index];
        if (cell.Markdown.IndexOf('{') < 0) {
            return;
        }
        if (!MarkdownGenericAttributeParser.TryConsumeTrailingAttributeBlock(
            cell.Markdown,
            out var markdownWithoutAttributeBlock,
            out var attributes,
            out var attributeStart,
            out var attributeEnd,
            requireLeadingWhitespace: true)) {
            return;
        }

        var sourceText = cell.Markdown.Substring(attributeStart, attributeEnd - attributeStart + 1);
        var startColumn = cell.SourceSpan.StartColumn ?? 1;
        var attributeStartColumn = AdvanceSourceColumn(startColumn, cell.Markdown, attributeStart);
        var attributeEndColumn = AdvanceSourceColumn(startColumn, cell.Markdown, attributeEnd + 1) - 1;
        var attributeSpan = CreateSpan(
            state,
            cell.SourceSpan.StartLine,
            attributeStartColumn,
            cell.SourceSpan.StartLine,
            attributeEndColumn);

        table.SetAttributes(attributes);
        MarkdownGenericAttributeSourceSpans.Set(table, sourceText, attributeSpan);
        cells[index] = CreateAdjustedTableCellSourceFragment(cell, markdownWithoutAttributeBlock, state);
    }

    private static TableCellSourceFragment CreateAdjustedTableCellSourceFragment(
        TableCellSourceFragment cell,
        string markdown,
        MarkdownReaderState state) {
        var text = UnescapeBackslashEscapesOutsideCodeSpans(markdown);
        var startColumn = cell.SourceSpan.StartColumn ?? 1;
        var effectiveLength = Math.Max(1, markdown?.Length ?? 0);
        var sourceSpan = CreateRequiredSpan(
            state,
            cell.SourceSpan.StartLine,
            startColumn,
            cell.SourceSpan.EndLine,
            startColumn + effectiveLength - 1);

        return new TableCellSourceFragment(markdown ?? string.Empty, text, sourceSpan);
    }

    private static List<InlineSequence> ParseTableInlineCells(IReadOnlyList<TableCellSourceFragment> cells, MarkdownLoadOptions options, MarkdownReaderState state) {
        var parsedCells = new List<InlineSequence>(cells?.Count ?? 0);
        if (cells == null) {
            return parsedCells;
        }

        for (int i = 0; i < cells.Count; i++) {
            parsedCells.Add(ParseTableCellInlines(cells[i], options, state));
        }
        return parsedCells;
    }

    private static List<IReadOnlyList<InlineSequence>> ParseTableInlineRows(IReadOnlyList<IReadOnlyList<TableCellSourceFragment>> rows, MarkdownLoadOptions options, MarkdownReaderState state) {
        var parsedRows = new List<IReadOnlyList<InlineSequence>>(rows.Count);
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            var row = rows[rowIndex];
            if (row == null || row.Count == 0) {
                parsedRows.Add(Array.Empty<InlineSequence>());
                continue;
            }

            var parsedRow = new List<InlineSequence>(row.Count);
            for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                parsedRow.Add(ParseTableCellInlines(row[cellIndex], options, state));
            }
            parsedRows.Add(parsedRow);
        }
        return parsedRows;
    }

    private static InlineSequence ParseTableCellInlines(TableCellSourceFragment cell, MarkdownLoadOptions options, MarkdownReaderState state) {
        if (string.IsNullOrEmpty(cell.Markdown)) {
            return new InlineSequence();
        }

        var (sanitized, sourceMap) = NormalizeTableCellInlineMarkdownWithSourceMap(cell, state);
        return ParseInlines(sanitized, options, state, sourceMap, TableCellHtmlMode.Parsed);
    }

    private static List<TableCell> BuildTableCells(
        IReadOnlyList<TableCellSourceFragment> cells,
        IReadOnlyList<InlineSequence> parsedCells,
        MarkdownLoadOptions options,
        MarkdownReaderState state) {
        var typedCells = new List<TableCell>(cells?.Count ?? 0);
        if (cells == null) {
            return typedCells;
        }

        for (int i = 0; i < cells.Count; i++) {
            typedCells.Add(BuildTableCell(cells[i], parsedCells[i], options, state));
        }
        return typedCells;
    }

    private static List<IReadOnlyList<TableCell>> BuildTableRows(
        IReadOnlyList<IReadOnlyList<TableCellSourceFragment>> rows,
        IReadOnlyList<IReadOnlyList<InlineSequence>> parsedRows,
        MarkdownLoadOptions options,
        MarkdownReaderState state) {
        var typedRows = new List<IReadOnlyList<TableCell>>(rows.Count);
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            var row = rows[rowIndex];
            if (row == null || row.Count == 0) {
                typedRows.Add(Array.Empty<TableCell>());
                continue;
            }

            typedRows.Add(BuildTableCells(row, parsedRows[rowIndex], options, state));
        }
        return typedRows;
    }

    private static TableCell BuildTableCell(
        TableCellSourceFragment cell,
        InlineSequence parsedCell,
        MarkdownLoadOptions options,
        MarkdownReaderState state) {
        if (string.IsNullOrEmpty(cell.Markdown)) {
            return new TableCell() {
                SourceSpan = state.CaptureSyntaxTree ? cell.SourceSpan : null
            };
        }

        var structuredCell = TryParseStructuredTableCellBlocks(cell, options, state);
        if (structuredCell.HasValue) {
            return new TableCell(structuredCell.Value.Blocks) {
                SourceSpan = state.CaptureSyntaxTree ? cell.SourceSpan : null,
                SyntaxChildren = structuredCell.Value.SyntaxChildren
            };
        }

        return new TableCell(new ParagraphBlock(parsedCell)) {
            SourceSpan = state.CaptureSyntaxTree ? cell.SourceSpan : null
        };
    }

    private static (IReadOnlyList<IMarkdownBlock> Blocks, IReadOnlyList<MarkdownSyntaxNode> SyntaxChildren)? TryParseStructuredTableCellBlocks(
        TableCellSourceFragment cell,
        MarkdownLoadOptions options,
        MarkdownReaderState state) {
        if (string.IsNullOrEmpty(cell.Markdown)) {
            return null;
        }
        if (!options.ParseTableCellBlocks) {
            return null;
        }

        if (cell.Markdown.IndexOf("<br", StringComparison.OrdinalIgnoreCase) < 0
            && !TableBlock.LooksLikeStructuredMarkdownCell(cell.Markdown)) {
            return null;
        }

        var normalized = BuildTableCellSourceLines(cell);
        if (!TableBlock.LooksLikeStructuredMarkdownCell(string.Join("\n", normalized.Select(line => line.Text)))) {
            return null;
        }

        var fragmentOptions = GetSharedDerivedOptions(options, state, MarkdownReaderDerivedOptions.TableCellBlocks, static source => {
            var clone = CloneOptionsWithoutFrontMatter(source);
            clone.Tables = false;
            return clone;
        });
        var fragmentState = CloneState(state);
        fragmentState.SuppressBlockGenericAttributes = false;
        fragmentState.SuppressHeadingGenericAttributes = false;
        var (blocks, syntaxChildren) = ParseNestedMarkdownBlocks(normalized, fragmentOptions, fragmentState);
        if (blocks.Count == 0) {
            return null;
        }

        if (TableBlock.ContainsUnsafeRawHtmlTableCellBlocks(blocks)) {
            return null;
        }

        if (blocks.Count == 1 && blocks[0] is ParagraphBlock) {
            return null;
        }

        return (blocks, syntaxChildren);
    }

    private readonly struct TableCellSourceFragment {
        public TableCellSourceFragment(string markdown, string text, MarkdownSourceSpan sourceSpan) {
            Markdown = markdown ?? string.Empty;
            Text = text ?? string.Empty;
            SourceSpan = sourceSpan;
        }

        public string Markdown { get; }
        public string Text { get; }
        public MarkdownSourceSpan SourceSpan { get; }
    }

    private static bool IsAlignmentRow(string line) {
        return TryAnalyzeTableRow(line, requireAlignmentCells: true, out _, out _, out _);
    }

    private static bool TryAnalyzeTableRow(
        string line,
        bool requireAlignmentCells,
        out int cellCount,
        out bool hasLeadingPipe,
        out bool hasTrailingPipe) =>
        TryAnalyzeTableRow(line, 0, line?.Length ?? 0, requireAlignmentCells, out cellCount, out hasLeadingPipe, out hasTrailingPipe);

    private static bool TryAnalyzeTableRow(
        MarkdownSourceLines lines,
        int index,
        bool requireAlignmentCells,
        out int cellCount,
        out bool hasLeadingPipe,
        out bool hasTrailingPipe) {
        lines.GetSlice(index, out var text, out int start, out int end);
        return TryAnalyzeTableRow(text, start, end, requireAlignmentCells, out cellCount, out hasLeadingPipe, out hasTrailingPipe);
    }

    // Reads line[lineStart..lineEnd) only, so a line of the source text is checked in place.
    private static bool TryAnalyzeTableRow(
        string line,
        int lineStart,
        int lineEnd,
        bool requireAlignmentCells,
        out int cellCount,
        out bool hasLeadingPipe,
        out bool hasTrailingPipe) {
        cellCount = 0;
        hasLeadingPipe = false;
        hasTrailingPipe = false;
        if (line == null) {
            return false;
        }

        int start = lineStart;
        int endExclusive = lineEnd;
        while (start < endExclusive && char.IsWhiteSpace(line[start])) start++;
        while (endExclusive > start && char.IsWhiteSpace(line[endExclusive - 1])) endExclusive--;
        if (endExclusive - start < 3) {
            return false;
        }

        // A row needs at least one pipe; most lines tested here are prose without one.
        if (line.IndexOf('|', start, endExclusive - start) < 0) {
            return false;
        }

        hasLeadingPipe = line[start] == '|';
        hasTrailingPipe = line[endExclusive - 1] == '|';
        int contentStart = hasLeadingPipe ? start + 1 : start;
        int contentEndExclusive = hasTrailingPipe ? endExclusive - 1 : endExclusive;
        int segmentStart = contentStart;
        int codeFenceLength = 0;
        bool sawPipe = hasLeadingPipe || hasTrailingPipe;

        for (int index = contentStart; index < contentEndExclusive; index++) {
            char value = line[index];
            if (value == '\\' && index + 1 < contentEndExclusive) {
                index++;
                continue;
            }

            if (value == '`') {
                int run = 1;
                while (index + run < contentEndExclusive && line[index + run] == '`') run++;
                if (codeFenceLength == 0) {
                    if (HasClosingBacktickRun(line, index + run, lineEnd, run)) codeFenceLength = run;
                } else if (run == codeFenceLength) {
                    codeFenceLength = 0;
                }
                index += run - 1;
                continue;
            }

            if (value != '|' || codeFenceLength != 0) {
                continue;
            }

            sawPipe = true;
            if (requireAlignmentCells && !IsAlignmentCell(line, segmentStart, index)) {
                return false;
            }
            cellCount++;
            segmentStart = index + 1;
        }

        if (!sawPipe) {
            return false;
        }
        if (requireAlignmentCells && !IsAlignmentCell(line, segmentStart, contentEndExclusive)) {
            return false;
        }
        cellCount++;
        return true;
    }

    private static bool IsAlignmentCell(string line, int start, int endExclusive) {
        while (start < endExclusive && char.IsWhiteSpace(line[start])) start++;
        while (endExclusive > start && char.IsWhiteSpace(line[endExclusive - 1])) endExclusive--;
        if (start >= endExclusive) {
            return false;
        }

        int dashCount = 0;
        for (int index = start; index < endExclusive; index++) {
            char value = line[index];
            if (value == '-') {
                dashCount++;
            } else if (value != ':' || (index != start && index != endExclusive - 1)) {
                return false;
            }
        }
        return dashCount > 0;
    }

    private static bool LooksLikeTableBodyRow(MarkdownSourceLines lines, int index, MarkdownLoadOptions options) {
        if (lines is null || index < 0 || index >= lines.Length) return false;
        var line = lines[index];
        if (string.IsNullOrWhiteSpace(line)) return false;

        if (options.RequireTableBodyRowPipes && !LooksLikeTableRow(line)) return false;
        return !IsTableTerminatingBlockStart(lines, index, options);
    }

    private static bool IsStandaloneTableGenericAttributeLine(string? line, MarkdownLoadOptions? options) =>
        options?.GenericAttributes == true && IsStandaloneGenericAttributeOnlyLine(line);

    private static bool IsTableTerminatingBlockStart(MarkdownSourceLines lines, int index, MarkdownLoadOptions options) {
        var line = lines[index] ?? string.Empty;
        if (options.IndentedCodeBlocks && CountLeadingIndentColumns(line) >= 4) return true;
        if (options.Headings && IsAtxHeading(line, out _, out _)) return true;
        if (options.FencedCode && IsCodeFenceOpen(line, out _, out _, out _)) return true;
        if (options.Paragraphs && IsParagraphInterruptingThematicBreakLine(line)) return true;
        if (options.UnorderedLists && IsParagraphInterruptingUnorderedListLine(line)) return true;
        if (options.OrderedLists && IsParagraphInterruptingOrderedListLine(line, options)) return true;
        if (options.Paragraphs && IsQuoteStarter(line)) return true;
        if (HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(line, options)) return true;
        if (IsCustomContainerOpeningLine(line, options)) return true;
        if (TryParseReferenceLinkDefinition(lines, index, options, out _, out _, out _, out _)) return true;
        if (options?.Footnotes == true && IsTableTerminatingFootnoteDefinitionStart(line)) return true;
        if (options?.Abbreviations == true && IsAbbreviationDefinitionLine(line)) return true;
        return false;
    }

    private static bool IsTableTerminatingFootnoteDefinitionStart(string line) {
        if (string.IsNullOrWhiteSpace(line)) return false;
        if (CountLeadingIndentColumns(line) > 3) return false;

        var trimmed = line.TrimStart();
        if (!(trimmed.Length > 4 && trimmed[0] == '[' && trimmed[1] == '^')) {
            return false;
        }

        int closing = trimmed.IndexOf(']');
        return closing >= 2
               && closing + 1 < trimmed.Length
               && trimmed[closing + 1] == ':';
    }

    private static MarkdownColumnAlignment ParseAlignmentCell(string cell) {
        var t = cell.Trim();
        if (t.Length == 0) return MarkdownColumnAlignment.None;
        bool left = t[0] == ':';
        bool right = t[t.Length - 1] == ':';
        if (left) return right ? MarkdownColumnAlignment.Center : MarkdownColumnAlignment.Left;
        return right ? MarkdownColumnAlignment.Right : MarkdownColumnAlignment.None;
    }

    private static List<string> SplitTableRow(string line) {
        if (line is null) return new List<string>();
        return SplitTableRowWithSourceInfo(line, absoluteLine: 1, state: null).Select(cell => cell.Text).ToList();
    }

    private static List<TableCellSourceFragment> SplitTableRowWithSourceInfo(string line, int absoluteLine, MarkdownReaderState? state) {
        if (line is null) {
            return new List<TableCellSourceFragment>();
        }

        int trimStart = 0;
        int trimEndExclusive = line.Length;
        while (trimStart < trimEndExclusive && char.IsWhiteSpace(line[trimStart])) {
            trimStart++;
        }
        while (trimEndExclusive > trimStart && char.IsWhiteSpace(line[trimEndExclusive - 1])) {
            trimEndExclusive--;
        }

        int contentStart = trimStart;
        int contentEndExclusive = trimEndExclusive;
        if (contentStart < contentEndExclusive && line[contentStart] == '|') {
            contentStart++;
        }
        if (contentEndExclusive > contentStart && line[contentEndExclusive - 1] == '|') {
            contentEndExclusive--;
        }

        var cells = new List<TableCellSourceFragment>();
        int segmentStart = contentStart;
        int index = contentStart;
        int codeFenceLen = 0;

        while (index < contentEndExclusive) {
            char ch = line[index];
            if (ch == '\\' && index + 1 < contentEndExclusive) {
                index += 2;
                continue;
            }

            if (ch == '`') {
                int run = 1;
                int tick = index + 1;
                while (tick < contentEndExclusive && line[tick] == '`') {
                    run++;
                    tick++;
                }

                if (codeFenceLen == 0) {
                    if (HasClosingBacktickRun(line, index + run, contentEndExclusive, run)) {
                        codeFenceLen = run;
                    }
                } else if (run == codeFenceLen) {
                    codeFenceLen = 0;
                }

                index += run;
                continue;
            }

            if (ch == '|' && codeFenceLen == 0) {
                cells.Add(CreateTableCellSourceFragment(line, segmentStart, index, absoluteLine, state));
                segmentStart = index + 1;
            }

            index++;
        }

        cells.Add(CreateTableCellSourceFragment(line, segmentStart, contentEndExclusive, absoluteLine, state));
        return cells;
    }

    private static IReadOnlyList<TablePipeSource> FindTablePipeSources(
        string line,
        int absoluteLine,
        MarkdownReaderState? state,
        int rowIndex) {
        if (line is null) {
            return Array.Empty<TablePipeSource>();
        }

        int trimStart = 0;
        int trimEndExclusive = line.Length;
        while (trimStart < trimEndExclusive && char.IsWhiteSpace(line[trimStart])) {
            trimStart++;
        }

        while (trimEndExclusive > trimStart && char.IsWhiteSpace(line[trimEndExclusive - 1])) {
            trimEndExclusive--;
        }

        if (trimStart >= trimEndExclusive) {
            return Array.Empty<TablePipeSource>();
        }

        List<TablePipeSource>? pipes = null;
        int codeFenceLen = 0;
        int index = trimStart;
        while (index < trimEndExclusive) {
            char ch = line[index];
            if (ch == '\\' && index + 1 < trimEndExclusive) {
                index += 2;
                continue;
            }

            if (ch == '`') {
                int run = 1;
                int tick = index + 1;
                while (tick < trimEndExclusive && line[tick] == '`') {
                    run++;
                    tick++;
                }

                if (codeFenceLen == 0) {
                    if (HasClosingBacktickRun(line, index + run, trimEndExclusive, run)) {
                        codeFenceLen = run;
                    }
                } else if (run == codeFenceLen) {
                    codeFenceLen = 0;
                }

                index += run;
                continue;
            }

            if (ch == '|' && codeFenceLen == 0) {
                pipes ??= new List<TablePipeSource>();
                var pipeColumn = GetVisualColumnForRawIndex(line, index);
                var span = CreateRequiredSpan(state, absoluteLine, pipeColumn, absoluteLine, pipeColumn);
                pipes.Add(new TablePipeSource(rowIndex, pipes.Count, span));
            }

            index++;
        }

        return pipes == null || pipes.Count == 0
            ? Array.Empty<TablePipeSource>()
            : pipes;
    }

    private static int GetVisualColumnForRawIndex(string line, int rawIndex) {
        var column = 1;
        var endExclusive = Math.Max(0, Math.Min(rawIndex, line?.Length ?? 0));
        for (var i = 0; i < endExclusive; i++) {
            column = MarkdownSourceColumns.AdvanceColumn(column, line![i]);
        }

        return column;
    }

    private static TableCellSourceFragment CreateTableCellSourceFragment(
        string line,
        int segmentStart,
        int segmentEndExclusive,
        int absoluteLine,
        MarkdownReaderState? state) {
        int trimmedStart = segmentStart;
        int trimmedEndExclusive = segmentEndExclusive;

        while (trimmedStart < trimmedEndExclusive && char.IsWhiteSpace(line[trimmedStart])) {
            trimmedStart++;
        }

        while (trimmedEndExclusive > trimmedStart && char.IsWhiteSpace(line[trimmedEndExclusive - 1])) {
            trimmedEndExclusive--;
        }

        bool hasContent = trimmedStart < trimmedEndExclusive;
        string markdown = hasContent
            ? line.Substring(trimmedStart, trimmedEndExclusive - trimmedStart)
            : string.Empty;
        string text = UnescapeBackslashEscapesOutsideCodeSpans(markdown);
        int startColumn = hasContent ? trimmedStart + 1 : segmentStart + 1;
        int endColumn = hasContent ? trimmedEndExclusive : Math.Max(startColumn, segmentEndExclusive);
        var span = CreateRequiredSpan(state, absoluteLine, startColumn, absoluteLine, endColumn);
        return new TableCellSourceFragment(markdown, text, span);
    }

    private static bool TryConsumeInlineRawHtmlTableCellTag(string markdown, int index, out int consumed) {
        consumed = 0;
        if (!TryConsumeRawInlineHtmlTag(markdown, index, out int rawHtmlTagLength)) {
            return false;
        }

        string rawTag = markdown.Substring(index, rawHtmlTagLength);
        if (!HtmlBlockParser.TryParseHtmlTag(rawTag, out var tagName, out _, out _)) {
            return false;
        }

        if (HtmlBlockParser.IsBlockOrRawTextHtmlTagName(tagName)) {
            return false;
        }

        consumed = rawHtmlTagLength;
        return true;
    }

    private static List<MarkdownSourceLineSlice> BuildTableCellSourceLines(TableCellSourceFragment cell) {
        var slices = new List<MarkdownSourceLineSlice>();
        if (string.IsNullOrEmpty(cell.Markdown)) {
            slices.Add(new MarkdownSourceLineSlice(string.Empty, cell.SourceSpan.StartLine, cell.SourceSpan.StartColumn ?? 1));
            return slices;
        }

        var current = new StringBuilder(cell.Markdown.Length);
        int absoluteLine = cell.SourceSpan.StartLine;
        int column = cell.SourceSpan.StartColumn ?? 1;
        int currentStartColumn = column;
        char blockFenceChar = '\0';
        int blockFenceLength = 0;

        void Flush() {
            slices.Add(new MarkdownSourceLineSlice(current.ToString(), absoluteLine, currentStartColumn));
            current.Clear();
            currentStartColumn = column;
        }

        for (int i = 0; i < cell.Markdown.Length; i++) {
            char ch = cell.Markdown[i];
            if (ch == '\\' && i + 1 < cell.Markdown.Length && IsBackslashEscapable(cell.Markdown[i + 1])) {
                current.Append(cell.Markdown, i, 2);
                column += 2;
                i++;
                continue;
            }

            if (TryConsumeTableCellLiteralToken(cell.Markdown, i, out int literalLength, ref blockFenceChar, ref blockFenceLength, preserveFencedCodeSpans: false)) {
                current.Append(cell.Markdown, i, literalLength);
                column += literalLength;
                i += literalLength - 1;
                continue;
            }

            if (ch == '\r') {
                if (i + 1 < cell.Markdown.Length && cell.Markdown[i + 1] == '\n') {
                    i++;
                }
                Flush();
                column++;
                currentStartColumn = column;
                continue;
            }

            if (ch == '\n') {
                Flush();
                column++;
                currentStartColumn = column;
                continue;
            }

            if (ch == '<' && TableBlock.TryConsumeBreakTag(cell.Markdown, i, out int consumed)) {
                Flush();
                column += consumed;
                currentStartColumn = column;
                i += consumed - 1;
                continue;
            }

            current.Append(ch);
            column++;
        }

        Flush();
        return slices;
    }

    private static string UnescapeBackslashEscapesOutsideCodeSpans(string value) {
        if (string.IsNullOrEmpty(value)) return value ?? string.Empty;
        if (value.IndexOf('\\') < 0) return value;

        var sb = t_unescapeBuilder ?? new StringBuilder(value.Length);
        t_unescapeBuilder = null;
        int i = 0;
        int codeFenceLen = 0;

        while (i < value.Length) {
            char ch = value[i];

            if (ch == '`') {
                int run = 1;
                int j = i + 1;
                while (j < value.Length && value[j] == '`') { run++; j++; }

                if (codeFenceLen == 0) {
                    if (HasClosingBacktickRun(value, j, run)) {
                        codeFenceLen = run;
                    }
                }
                else if (run == codeFenceLen) codeFenceLen = 0;

                sb.Append(value, i, run);
                i += run;
                continue;
            }

            if (ch == '\\' && codeFenceLen == 0 && i + 1 < value.Length) {
                char next = value[i + 1];
                if (IsBackslashEscapable(next)) {
                    sb.Append(next);
                    i += 2;
                    continue;
                }
            }

            sb.Append(ch);
            i++;
        }

        // Only removed escapes shorten the text, so the same length means the same text.
        string unescaped = sb.Length == value.Length ? value : sb.ToString();
        if (sb.Capacity <= MaximumRetainedUnescapeBuilderCapacity) {
            sb.Clear();
            t_unescapeBuilder = sb;
        }

        return unescaped;
    }

    // Rows are unescaped cell by cell, so one builder per thread serves them all.
    private const int MaximumRetainedUnescapeBuilderCapacity = 4096;
    [ThreadStatic] private static StringBuilder? t_unescapeBuilder;

    private static bool HasClosingBacktickRun(string text, int start, int runLength) =>
        !string.IsNullOrEmpty(text) && HasClosingBacktickRun(text, start, text.Length, runLength);

    // Looks for the run in text[start..endExclusive) only, so a row's cell content is searched
    // without copying it out of the line.
    private static bool HasClosingBacktickRun(string text, int start, int endExclusive, int runLength) {
        if (start >= endExclusive) return false;

        for (int i = start; i < endExclusive; i++) {
            if (text[i] != '`') continue;

            int run = 1;
            int j = i + 1;
            while (j < endExclusive && text[j] == '`') {
                run++;
                j++;
            }

            if (run == runLength) return true;
            i = j - 1;
        }

        return false;
    }

}
