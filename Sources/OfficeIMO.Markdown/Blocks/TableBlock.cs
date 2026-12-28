using System.Globalization;
using System.Text;

namespace OfficeIMO.Markdown;

/// <summary>
/// Pipe table with optional header row.
/// </summary>
public sealed partial class TableBlock : MarkdownBlock, IMarkdownBlock, ISyntaxMarkdownBlock, IChildMarkdownBlockContainer, ISyntaxChildrenMarkdownBlock, IOwnedSyntaxChildrenMarkdownBlock, IHtmlAppendableMarkdownBlock {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    internal const int MaxEffectiveColumnCount = 4096;
    internal const string HeaderlessSingleRowTableMarker = "<!-- OfficeIMO:RTF:HeaderlessSingleRowTable -->";

    private IReadOnlyList<TableCell>? _cachedHeaderCells;
    private IReadOnlyList<IReadOnlyList<TableCell>>? _cachedRowCells;
    private TableRow? _cachedHeaderRow;
    private IReadOnlyList<TableRow>? _cachedBodyRows;
    private ulong? _cachedCellContentSignature;
    private bool _cachedUsesStructuredCells;
    private int _cachedCellColumnCount = -1;
    private bool _structuredCellsAreOwned;
    private bool _rowTextsKept;

    internal List<string> HeaderList { get; } = new List<string>();
    internal List<IReadOnlyList<string>> RowList { get; } = new List<IReadOnlyList<string>>();
    internal List<OfficeAlignment?> AlignmentList { get; } = new List<OfficeAlignment?>();
    internal List<OfficeLength?> ColumnWidthList { get; } = new List<OfficeLength?>();
    internal List<double> ColumnWidthWeightList { get; } = new List<double>();

    /// <summary>Optional header cells. Use <see cref="AddColumn"/> to add one.</summary>
    public IReadOnlyList<string> Headers => HeaderList;
    /// <summary>Typed header cell content.</summary>
    public IReadOnlyList<TableCell> HeaderCells => GetOrBuildHeaderCells();
    /// <summary>Typed header row, or <c>null</c> when the table has no header.</summary>
    public TableRow? HeaderRow => GetOrBuildHeaderRow();
    /// <summary>Parsed inline representation of the current header cells.</summary>
    public IReadOnlyList<InlineSequence> HeaderInlines => BuildHeaderInlines();
    /// <summary>Data rows. Use <see cref="AddRow(string[])"/> and <see cref="RemoveRow"/> to change them.</summary>
    public IReadOnlyList<IReadOnlyList<string>> Rows => RowList;
    /// <summary>Typed row cell content.</summary>
    public IReadOnlyList<IReadOnlyList<TableCell>> RowCells => GetOrBuildRowCells();
    /// <summary>Typed body rows.</summary>
    public IReadOnlyList<TableRow> BodyRows => GetOrBuildBodyRows();
    /// <summary>Structured child blocks flattened from header and body cells in table order.</summary>
    public IReadOnlyList<IMarkdownBlock> ChildBlocks => BuildChildBlocks();
    /// <summary>Enumerates header and body rows in document order.</summary>
    public IEnumerable<TableRow> EnumerateRows() {
        var header = HeaderRow;
        if (header != null) {
            yield return header;
        }

        var rows = BodyRows;
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            yield return rows[rowIndex];
        }
    }

    /// <summary>Enumerates header and body cells in document order, preserving row/column metadata on each cell.</summary>
    public IEnumerable<TableCell> EnumerateCells() {
        var headers = HeaderCells;
        for (int i = 0; i < headers.Count; i++) {
            yield return headers[i];
        }

        var rows = RowCells;
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            var row = rows[rowIndex];
            for (int columnIndex = 0; columnIndex < row.Count; columnIndex++) {
                yield return row[columnIndex];
            }
        }
    }

    /// <summary>Gets a body cell by zero-based row and column index.</summary>
    public TableCell? GetCell(int rowIndex, int columnIndex) {
        if (rowIndex < 0 || columnIndex < 0) {
            return null;
        }

        var rows = RowCells;
        if (rowIndex >= rows.Count) {
            return null;
        }

        var row = rows[rowIndex];
        return columnIndex < row.Count ? row[columnIndex] : null;
    }

    /// <summary>Gets a header cell by zero-based column index.</summary>
    public TableCell? GetHeaderCell(int columnIndex) {
        if (columnIndex < 0) {
            return null;
        }

        var headers = HeaderCells;
        return columnIndex < headers.Count ? headers[columnIndex] : null;
    }
    /// <summary>Parsed inline representation of the current data rows.</summary>
    public IReadOnlyList<IReadOnlyList<InlineSequence>> RowInlines => BuildRowInlines();
    /// <summary>Optional column alignments per column (used when headers are present).</summary>
    public IReadOnlyList<OfficeAlignment?> Alignments => AlignmentList;
    /// <summary>Optional fixed physical column widths. Null entries are sized by weights or defaults.</summary>
    public IReadOnlyList<OfficeLength?> ColumnWidths => ColumnWidthList;
    /// <summary>Optional relative column width weights. Missing columns default to 1.0 in consumers that support widths.</summary>
    public IReadOnlyList<double> ColumnWidthWeights => ColumnWidthWeightList;

    /// <summary>Adds a header column with an optional alignment and fixed width.</summary>
    /// <param name="header">The header text.</param>
    /// <param name="alignment">The column alignment, or <see langword="null"/> for the default.</param>
    /// <param name="width">A fixed physical width, or <see langword="null"/> to size the column by weights or defaults.</param>
    /// <returns>This table.</returns>
    public TableBlock AddColumn(string header, OfficeAlignment? alignment = null, OfficeLength? width = null) {
        if (header == null) throw new ArgumentNullException(nameof(header));
        int column = HeaderList.Count;
        HeaderList.Add(header);
        if (alignment.HasValue || AlignmentList.Count > column) SetColumnValue(AlignmentList, column, alignment);
        if (width.HasValue || ColumnWidthList.Count > column) SetColumnValue(ColumnWidthList, column, width);
        InvalidateRealizedCellCache();
        return this;
    }

    /// <summary>Adds a data row. Null cells are written as empty cells.</summary>
    /// <param name="cells">The cell text, in column order.</param>
    /// <returns>This table.</returns>
    public TableBlock AddRow(params string[] cells) => AddRow((IEnumerable<string>)cells);

    /// <summary>Adds a data row. Null cells are written as empty cells.</summary>
    /// <param name="cells">The cell text, in column order.</param>
    /// <returns>This table.</returns>
    public TableBlock AddRow(IEnumerable<string> cells) {
        if (cells == null) throw new ArgumentNullException(nameof(cells));
        var row = new List<string>();
        foreach (string? cell in cells) row.Add(cell ?? string.Empty);
        RowList.Add(row.ToArray());
        InvalidateRealizedCellCache();
        return this;
    }

    /// <summary>Removes the data row at <paramref name="index"/>.</summary>
    /// <param name="index">The zero-based row index.</param>
    public void RemoveRow(int index) {
        if (index < 0 || index >= RowList.Count) throw new ArgumentOutOfRangeException(nameof(index));
        RowList.RemoveAt(index);
        if (index < AdditionalHeaderRowCount) AdditionalHeaderRowCount--;
        InvalidateRealizedCellCache();
    }

    private static void SetColumnValue<T>(List<T?> values, int column, T? value) where T : struct {
        while (values.Count <= column) values.Add(null);
        values[column] = value;
    }
    /// <summary>Number of rows skipped due to table limits.</summary>
    public int SkippedRowCount { get; internal set; }
    /// <summary>Number of columns skipped due to table limits.</summary>
    public int SkippedColumnCount { get; internal set; }
    internal List<InlineSequence>? ParsedHeaders { get; private set; }
    internal List<IReadOnlyList<InlineSequence>>? ParsedRows { get; private set; }
    internal ulong? ParsedContentSignature { get; private set; }
    internal List<TableCell>? StructuredHeaders { get; private set; }
    internal List<IReadOnlyList<TableCell>>? StructuredRows { get; private set; }
    internal ulong? StructuredContentSignature { get; private set; }
    internal MarkdownSourceSpan? AlignmentRowSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 1, value); }
    internal IReadOnlyList<TableAlignmentCellSource> AlignmentCellSources { get => ReadSourceInformation(ref field); private set => WriteSourceInformation(ref field, value); } = Array.Empty<TableAlignmentCellSource>();
    internal IReadOnlyList<TablePipeSource> PipeSources { get => ReadSourceInformation(ref field); private set => WriteSourceInformation(ref field, value); } = Array.Empty<TablePipeSource>();
    internal bool PreserveHeaderlessSingleRowTable { get; set; }
    internal bool UseHeaderColumnCountForRendering { get; set; }
    internal bool CellsContainRenderedMarkdown { get; set; }

    // When a table is produced by the reader, we keep the parse options/state so inline parsing in cells
    // (links/emphasis/etc) can honor URL safety settings and reference-style link definitions.
    internal MarkdownLoadOptions? InlineRenderOptions { get; set; }
    internal MarkdownReaderState? InlineRenderState { get; set; }

    internal void SetParsedCells(
        IReadOnlyList<InlineSequence>? headers,
        IReadOnlyList<IReadOnlyList<InlineSequence>>? rows,
        ulong contentSignature) {
        ParsedHeaders = headers == null ? null : new List<InlineSequence>(headers);
        if (rows == null) {
            ParsedRows = null;
        } else {
            ParsedRows = new List<IReadOnlyList<InlineSequence>>(rows.Count);
            for (int i = 0; i < rows.Count; i++) {
                var row = rows[i];
                ParsedRows.Add(row == null ? Array.Empty<InlineSequence>() : new List<InlineSequence>(row));
            }
        }

        ParsedContentSignature = contentSignature;
        InvalidateRealizedCellCache();
    }

    internal void SetStructuredCells(
        IReadOnlyList<TableCell>? headers,
        IReadOnlyList<IReadOnlyList<TableCell>>? rows,
        ulong contentSignature) {
        StructuredHeaders = headers == null ? null : CloneStructuredRow(headers);
        if (rows == null) {
            StructuredRows = null;
        } else {
            StructuredRows = new List<IReadOnlyList<TableCell>>(rows.Count);
            for (int i = 0; i < rows.Count; i++) {
                StructuredRows.Add(rows[i] == null ? Array.Empty<TableCell>() : CloneStructuredRow(rows[i]));
            }
        }

        StructuredContentSignature = contentSignature;
        _structuredCellsAreOwned = false;
        InvalidateRealizedCellCache();
    }

    /// <summary>
    /// Transfers converter-owned structured cells into this table without cloning a model that
    /// was created exclusively for this table.
    /// </summary>
    internal void SetOwnedStructuredCells(
        List<TableCell>? headers,
        List<IReadOnlyList<TableCell>>? rows,
        ulong contentSignature) {
        StructuredHeaders = headers;
        StructuredRows = rows;
        StructuredContentSignature = contentSignature;
        _structuredCellsAreOwned = true;
        InvalidateRealizedCellCache();
    }

    internal void SetAlignmentRowSourceSpan(MarkdownSourceSpan sourceSpan) {
        AlignmentRowSourceSpan = sourceSpan;
    }

    internal void SetAlignmentCellSources(IReadOnlyList<TableAlignmentCellSource>? sources) {
        AlignmentCellSources = sources == null || sources.Count == 0
            ? Array.Empty<TableAlignmentCellSource>()
            : sources.ToArray();
    }

    internal void SetPipeSources(IReadOnlyList<TablePipeSource>? sources) {
        PipeSources = sources == null || sources.Count == 0
            ? Array.Empty<TablePipeSource>()
            : sources.ToArray();
    }

    /// <inheritdoc />
    string IMarkdownBlock.RenderMarkdown() {
        static void AppendRow(StringBuilder builder, IReadOnlyList<string> cells) {
            builder.Append("| ");
            for (int i = 0; i < cells.Count; i++) {
                if (i > 0) builder.Append(" | ");
                builder.Append(cells[i]);
            }
            builder.Append(" |\n");
        }

        bool useStructuredCells = StructuredContentSignature.HasValue && StructuredContentSignature.Value == ComputeContentSignature();
        // Pipe tables have no merged cells: the text stays in the first covered cell and the others are written empty.
        IReadOnlyList<int[]>? layout = useStructuredCells && HasMergedCells() ? LayOutMergedCellsCore() : null;
        int layoutRow = 0;
        int columnCount = layout is { Count: > 0 } ? layout[0].Length : GetEffectiveColumnCount();
        bool preserveMarkdownEscapes = useStructuredCells || CellsContainRenderedMarkdown;

        var sb = MarkdownStringBuilderCache.Acquire();
        if (Headers.Count > 0) {
            AppendMarkdownRow(
                sb,
                useStructuredCells ? StructuredHeaders : null,
                HeaderList.AsReadOnlyList(),
                columnCount,
                preserveMarkdownEscapes,
                withTableAttributes: true,
                layout?[layoutRow++]);

            var alignRow = new string[columnCount];
            for (int i = 0; i < columnCount; i++) {
                var a = GetAlignment(i);
                alignRow[i] = a switch { OfficeAlignment.Left => ":---", OfficeAlignment.Center => ":---:", OfficeAlignment.Right => "---:", _ => "---" };
            }
            AppendRow(sb, alignRow);

        } else if (PreserveHeaderlessSingleRowTable && Rows.Count == 1) {
            sb.Append(HeaderlessSingleRowTableMarker).Append('\n');
        }

        for (int rowIndex = 0; rowIndex < Rows.Count; rowIndex++) {
            AppendMarkdownRow(
                sb,
                useStructuredCells && StructuredRows != null && rowIndex < StructuredRows.Count
                    ? StructuredRows[rowIndex]
                    : null,
                Rows[rowIndex],
                columnCount,
                preserveMarkdownEscapes,
                withTableAttributes: rowIndex == 0 && Headers.Count == 0,
                layout?[layoutRow++]);
        }

        while (sb.Length > 0 && sb[sb.Length - 1] == '\n') {
            sb.Length--;
        }

        return MarkdownStringBuilderCache.GetStringAndRelease(sb);
    }

    private void AppendMarkdownRow(
        StringBuilder sb,
        IReadOnlyList<TableCell>? structuredRow,
        IReadOnlyList<string>? fallbackRow,
        int columnCount,
        bool preserveMarkdownEscapes,
        bool withTableAttributes,
        int[]? layout) {
        if (structuredRow != null && layout != null) {
            structuredRow = Array.ConvertAll(layout, cellIndex => cellIndex < 0 ? new TableCell() : structuredRow[cellIndex]);
        }

        IReadOnlyList<TableCell>? cells = structuredRow != null && structuredRow.Count == columnCount && (layout != null || HasOnlySingleColumnCells(structuredRow))
            ? structuredRow
            : null;
        string[]? texts = cells == null
            ? PrepareEscapedMarkdownRow(structuredRow, fallbackRow, columnCount, preserveMarkdownEscapes)
            : null;
        int count = cells?.Count ?? texts!.Length;
        sb.Append("| ");
        for (int i = 0; i < count; i++) {
            if (i > 0) sb.Append(" | ");
            if (texts != null) {
                sb.Append(texts[i]);
            } else {
                int start = sb.Length;
                cells![i]?.AppendMarkdown(sb);
                EscapeAppendedMarkdownCell(sb, start, preserveMarkdownEscapes);
            }

            if (i == 0 && withTableAttributes && !Attributes.IsEmpty) {
                sb.Append(EscapeRenderedMarkdownCell(MarkdownAttributeBlockRenderer.RenderTrailing(Attributes)));
            }
        }

        sb.Append(" |\n");
    }

    /// <inheritdoc />
    string IMarkdownBlock.RenderHtml() {
        var sb = new StringBuilder();
        AppendHtml(sb);
        return sb.ToString();
    }

    void IHtmlAppendableMarkdownBlock.AppendHtml(StringBuilder builder) => AppendHtml(builder);

    private void AppendHtml(StringBuilder sb) {
        IReadOnlyList<int[]>? layout = LayOutMergedCells();
        int headerRowCount = HeaderRowCount;
        bool[] numericColumns = ResolveNumericColumns(layout);
        sb.Append("<table").Append(MarkdownHtmlAttributes.Render(Attributes, null)).Append(">");
        int columnCount = GetEffectiveColumnCount();
        AppendColumnGroupHtml(sb, columnCount);
        // The cell text is hashed once for the whole render.
        ulong contentSignature = ComputeContentSignature();
        EnsureRealizedCells(contentSignature, columnCount);
        var headerCells = _cachedHeaderCells ?? Array.Empty<TableCell>();
        var rowCells = _cachedRowCells ?? Array.Empty<IReadOnlyList<TableCell>>();
        bool structuredCellsAreCurrent = StructuredContentSignature.HasValue && StructuredContentSignature.Value == contentSignature;
        // Parsed cell inlines are a fallback for a row without typed cells, so they are built only then.
        IReadOnlyList<IReadOnlyList<InlineSequence>>? rowInlines = null;
        if (Headers.Count > 0) {
            sb.Append("<thead><tr>");
            var currentStructuredHeaders = structuredCellsAreCurrent ? StructuredHeaders : null;
            var htmlHeaders = GetHtmlRowCells(currentStructuredHeaders, columnCount, UseHeaderColumnCountForRendering)
                ?? GetHtmlRowCells(headerCells, columnCount);
            int headerRenderCount = Math.Min(GetPreparedCellCount(HeaderList.AsReadOnlyList(), columnCount), htmlHeaders.Count);
            AppendRowHtml(sb, "th", htmlHeaders, headerRenderCount, layout?[0], numericColumns);
            sb.Append(headerRowCount > 1 ? "</tr>" : "</tr></thead>");
        }
        if (Rows.Count > 0) {
            if (headerRowCount <= 1) sb.Append("<tbody>");
            for (int rowIndex = 0; rowIndex < Rows.Count; rowIndex++) {
                bool isHeaderRow = rowIndex + 1 < headerRowCount;
                var row = Rows[rowIndex];
                var currentStructuredRow = structuredCellsAreCurrent && StructuredRows != null && rowIndex < StructuredRows.Count
                    ? StructuredRows[rowIndex]
                    : null;
                var structuredCells = GetHtmlRowCells(currentStructuredRow, columnCount, UseHeaderColumnCountForRendering)
                    ?? (rowIndex < rowCells.Count ? GetHtmlRowCells(rowCells[rowIndex], columnCount) : null);
                sb.Append("<tr>");
                if (structuredCells != null) {
                    int renderCellCount = Math.Min(GetPreparedCellCount(row, columnCount), structuredCells.Count);
                    AppendRowHtml(sb, isHeaderRow ? "th" : "td", structuredCells, renderCellCount,
                        layout?[rowIndex + (Headers.Count > 0 ? 1 : 0)], numericColumns);
                } else {
                    var cells = PrepareRowCells(row, columnCount);
                    rowInlines ??= BuildRowInlines(contentSignature, columnCount);
                    var parsedCells = rowIndex < rowInlines.Count
                        ? PrepareParsedRowCells(rowInlines[rowIndex], columnCount)
                        : null;
                    for (int i = 0; i < cells.Count; i++) {
                        sb.Append("<td").Append(RenderCellAttributes(null, GetHtmlAlignment(i, numericColumns))).Append('>');
                        sb.Append(RenderCellHtml(cells[i], null, parsedCells?[i]));
                        sb.Append("</td>");
                    }
                }
                sb.Append("</tr>");
                if (isHeaderRow && rowIndex + 2 == headerRowCount) sb.Append(rowIndex + 1 < Rows.Count ? "</thead><tbody>" : "</thead>");
            }
            if (Rows.Count >= headerRowCount) sb.Append("</tbody>");
        }
        sb.Append("</table>");
    }

    private void AppendRowHtml(StringBuilder sb, string tag, IReadOnlyList<TableCell> cells, int count, int[]? layout, bool[] numericColumns) {
        int column = 0;
        for (int i = 0; i < count; i++, column++) {
            while (layout != null && column < layout.Length && layout[column] != i) column++;
            AppendCellHtml(sb, tag, cells[i], GetHtmlAlignment(column, numericColumns));
        }
    }

    private static void AppendCellHtml(StringBuilder sb, string tag, TableCell cell, OfficeAlignment? alignment) {
        sb.Append('<').Append(tag).Append(RenderCellAttributes(cell, alignment)).Append('>');
        cell.AppendHtml(sb);
        sb.Append("</").Append(tag).Append('>');
    }

    // Number of cells PrepareRowCells would give the row.
    private static int GetPreparedCellCount(IReadOnlyList<string>? row, int columnCount) =>
        columnCount > 0 ? columnCount : row?.Count ?? 0;

    // The cells one HTML row shows: the row padded or cut to
    // the column count, with missing cells empty. Rendering only reads the cells, so the row's own cells
    // are used instead of copies.
    private static IReadOnlyList<TableCell> GetHtmlRowCells(IReadOnlyList<TableCell>? row, int columnCount) {
        int rowCount = row?.Count ?? 0;
        int count = columnCount > 0 ? columnCount : rowCount;
        if (count == 0) {
            return Array.Empty<TableCell>();
        }

        if (rowCount == count && !ContainsNullCell(row!)) {
            return row!;
        }

        var cells = new TableCell[count];
        for (int i = 0; i < count; i++) {
            cells[i] = i < rowCount ? row![i] ?? new TableCell() : new TableCell();
        }

        return cells;
    }

    // The cells one HTML row shows without padding: spans past the last
    // column are cut. Only a cell whose span is cut is copied.
    private static IReadOnlyList<TableCell>? GetHtmlRowCells(IReadOnlyList<TableCell>? row, int maxLogicalColumnCount, bool padToLogicalColumnCount) {
        if (row == null) {
            return null;
        }

        if (padToLogicalColumnCount) {
            return GetHtmlRowCells(row, maxLogicalColumnCount);
        }

        if (row.Count == 0 || maxLogicalColumnCount <= 0) {
            return Array.Empty<TableCell>();
        }

        var cells = new List<TableCell>(Math.Min(row.Count, maxLogicalColumnCount));
        int remainingColumns = maxLogicalColumnCount;
        for (int i = 0; i < row.Count && remainingColumns > 0; i++) {
            TableCell cell = row[i] ?? new TableCell();
            int columnSpan = Math.Max(1, cell.ColumnSpan);
            if (columnSpan > remainingColumns) {
                cell = CloneStructuredCell(cell);
                cell.ColumnSpan = remainingColumns;
                columnSpan = remainingColumns;
            }

            cells.Add(cell);
            remainingColumns -= columnSpan;
        }

        return cells;
    }

    private static bool ContainsNullCell(IReadOnlyList<TableCell> row) {
        for (int i = 0; i < row.Count; i++) {
            if (row[i] == null) {
                return true;
            }
        }

        return false;
    }

    IReadOnlyList<IMarkdownBlock> IChildMarkdownBlockContainer.ChildBlocks => ChildBlocks;

    private void AppendColumnGroupHtml(StringBuilder sb, int columnCount) {
        if (!HasColumnWidthHints(columnCount)) {
            return;
        }

        double totalWeight = 0D;
        for (int i = 0; i < columnCount; i++) {
            if (i < ColumnWidthWeights.Count && ColumnWidthWeights[i] > 0D && !double.IsNaN(ColumnWidthWeights[i]) && !double.IsInfinity(ColumnWidthWeights[i])) {
                totalWeight += ColumnWidthWeights[i];
            } else {
                totalWeight += 1D;
            }
        }

        sb.Append("<colgroup>");
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            double? fixedWidth = columnIndex < ColumnWidths.Count ? ColumnWidths[columnIndex]?.ToPoints() : null;
            if (fixedWidth.HasValue && fixedWidth.Value > 0D) {
                sb.Append("<col style=\"width:");
                sb.Append(fixedWidth.Value.ToString("0.###", CultureInfo.InvariantCulture));
                sb.Append("pt\">");
                continue;
            }

            if (ColumnWidthWeights.Count == 0 || totalWeight <= 0D) {
                sb.Append("<col>");
                continue;
            }

            double weight = columnIndex < ColumnWidthWeights.Count && ColumnWidthWeights[columnIndex] > 0D &&
                !double.IsNaN(ColumnWidthWeights[columnIndex]) && !double.IsInfinity(ColumnWidthWeights[columnIndex])
                ? ColumnWidthWeights[columnIndex]
                : 1D;
            double percentage = weight / totalWeight * 100D;
            sb.Append("<col style=\"width:");
            sb.Append(percentage.ToString("0.###", CultureInfo.InvariantCulture));
            sb.Append("%\">");
        }

        sb.Append("</colgroup>");
    }

    private bool HasColumnWidthHints(int columnCount) {
        if (columnCount <= 0) {
            return false;
        }

        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            if (columnIndex < ColumnWidths.Count && ColumnWidths[columnIndex].HasValue) {
                return true;
            }
        }

        return ColumnWidthWeights.Count > 0;
    }

    private OfficeAlignment? GetHtmlAlignment(int index, bool[] numericColumns) {
        OfficeAlignment? authored = GetAlignment(index);
        return authored == null && index < numericColumns.Length && numericColumns[index]
            ? OfficeAlignment.Right
            : authored;
    }

    // Styled HTML right-aligns columns of numbers that the source left unaligned, as the visual design asks.
    // Plain and GitHub-compatible output keep the source alignment exactly.
    private bool[] ResolveNumericColumns(IReadOnlyList<int[]>? layout) {
        var options = HtmlRenderContext.Options;
        if (options == null || HtmlRenderer.GetEffectiveStyle(options) == OfficeHtmlStyle.Plain || options.GitHubTaskListHtml || Rows.Count == 0) {
            return Array.Empty<bool>();
        }

        int headerRowCount = Headers.Count > 0 ? 1 : 0;
        int columnCount = layout is { Count: > 0 } ? layout[0].Length : GetEffectiveColumnCount();
        var numeric = new bool[columnCount];
        for (int column = 0; column < columnCount; column++) {
            bool any = false;
            bool all = true;
            for (int rowIndex = Math.Max(0, HeaderRowCount - 1); rowIndex < Rows.Count; rowIndex++) {
                IReadOnlyList<string> row = Rows[rowIndex];
                int cell = layout == null ? column : layout[rowIndex + headerRowCount][column];
                string value = cell >= 0 && cell < row.Count ? row[cell] ?? string.Empty : string.Empty;
                if (value.Trim().Length == 0) continue;
                any = true;
                if (!global::OfficeIMO.Internal.OfficeThemeCssTokens.IsNumericText(value.Replace("\\", string.Empty).Replace("*", string.Empty))) {
                    all = false;
                    break;
                }
            }
            numeric[column] = any && all;
        }

        return numeric;
    }

    private static string RenderCellAttributes(TableCell? cell, OfficeAlignment? alignment) {
        if (cell == null) {
            return RenderStyleAttribute(alignment, null);
        }

        StringBuilder? attributes = null;
        if (cell.ColumnSpan > 1) {
            attributes ??= new StringBuilder();
            attributes.Append(" colspan=\"");
            attributes.Append(cell.ColumnSpan.ToString(CultureInfo.InvariantCulture));
            attributes.Append('"');
        }

        if (cell.RowSpan > 1) {
            attributes ??= new StringBuilder();
            attributes.Append(" rowspan=\"");
            attributes.Append(cell.RowSpan.ToString(CultureInfo.InvariantCulture));
            attributes.Append('"');
        }

        string styleAttribute = RenderStyleAttribute(alignment, cell);
        if (styleAttribute.Length > 0) {
            attributes ??= new StringBuilder();
            attributes.Append(styleAttribute);
        }

        return attributes?.ToString() ?? string.Empty;
    }

    private static string RenderStyleAttribute(OfficeAlignment? alignment, TableCell? cell) {
        StringBuilder? style = null;
        OfficeAlignment? effectiveAlignment = cell != null && cell.Alignment != null ? cell.Alignment : alignment;
        string alignAttribute = string.Empty;
        if (effectiveAlignment != null) {
            string alignmentValue = effectiveAlignment switch {
                OfficeAlignment.Center => "center",
                OfficeAlignment.Right => "right",
                _ => "left"
            };
            if (HtmlRenderContext.Options?.GitHubTableAlignmentHtml == true) {
                alignAttribute = " align=\"" + alignmentValue + "\"";
            } else {
                style ??= new StringBuilder();
                style.Append("text-align:");
                style.Append(alignmentValue);
            }
        }

        AppendStyleDeclaration(ref style, "background-color", cell?.FillColor?.ToCssColor());
        AppendStyleDeclaration(ref style, "color", cell?.TextColor?.ToCssColor());
        if (cell?.Bold == true) {
            AppendStyleDeclaration(ref style, "font-weight", "bold");
        }

        if (cell?.Italic == true) {
            AppendStyleDeclaration(ref style, "font-style", "italic");
        }

        if (cell?.Underline == true || cell?.Strikethrough == true) {
            string decoration = cell.Underline && cell.Strikethrough ? "underline line-through" : cell.Underline ? "underline" : "line-through";
            AppendStyleDeclaration(ref style, "text-decoration", decoration);
        }

        return style == null || style.Length == 0 ? alignAttribute : alignAttribute + " style=\"" + style + "\"";
    }

    private static void AppendStyleDeclaration(ref StringBuilder? style, string name, string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return;
        }

        if (style != null && style.Length > 0) {
            style.Append(';');
        }

        style ??= new StringBuilder();
        style.Append(name);
        style.Append(':');
        style.Append(HtmlTextEncoder.Encode(value!.Trim(), HtmlRenderContext.Options));
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (TableBlock)captured;
        AlignmentRowSourceSpan = source.AlignmentRowSourceSpan;
        AlignmentCellSources = source.AlignmentCellSources;
        PipeSources = source.PipeSources;
        InlineRenderOptions = source.InlineRenderOptions;
        InlineRenderState = source.InlineRenderState;
    }

    /// <summary>
    /// Enumerates the parsed cells this table keeps outside the object tree: the inline parse of cells
    /// read as blocks, and parsed cells of rows padded or cut to the column count.
    /// </summary>
    internal IEnumerable<MarkdownObject> EnumerateDetachedObjects() {
        foreach (var cell in EnumerateRows(ParsedHeaders, ParsedRows)) {
            yield return cell;
        }

        foreach (var cell in EnumerateRows(StructuredHeaders, StructuredRows)) {
            yield return cell;
        }
    }

    private static IEnumerable<MarkdownObject> EnumerateRows<T>(List<T>? headers, List<IReadOnlyList<T>>? rows) where T : MarkdownObject {
        if (headers != null) {
            for (int i = 0; i < headers.Count; i++) {
                yield return headers[i];
            }
        }

        if (rows == null) {
            yield break;
        }

        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            var row = rows[rowIndex];
            for (int i = 0; i < row.Count; i++) {
                yield return row[i];
            }
        }
    }
}
