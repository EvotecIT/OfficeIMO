namespace OfficeIMO.AsciiDoc;

internal sealed class AsciiDocTableConfiguration {
    internal AsciiDocTableConfiguration(AsciiDocTableFormat format, string separator, IReadOnlyList<char> columnStyles, bool header) {
        Format = format;
        Separator = separator;
        ColumnStyles = columnStyles;
        Header = header;
    }

    internal AsciiDocTableFormat Format { get; }
    internal string Separator { get; }
    internal int? ColumnCount => ColumnStyles.Count == 0 ? null : ColumnStyles.Count;
    internal IReadOnlyList<char> ColumnStyles { get; }
    internal bool Header { get; }

    internal static AsciiDocTableConfiguration Create(string delimiter, IReadOnlyList<AsciiDocBlockAttributeList> metadata, int maximumColumns) {
        string? formatValue = GetNamedValue(metadata, "format");
        AsciiDocTableFormat format = delimiter == ",==="
            ? AsciiDocTableFormat.Csv
            : delimiter == ":==="
                ? AsciiDocTableFormat.Dsv
                : ParseFormat(formatValue);
        string? separatorValue = GetNamedValue(metadata, "separator");
        string separator = DecodeSeparator(separatorValue) ?? DefaultSeparator(format);
        IReadOnlyList<char> columns = ParseColumns(GetNamedValue(metadata, "cols"), maximumColumns);
        bool header = HasOption(metadata, "header");
        return new AsciiDocTableConfiguration(format, separator, columns, header);
    }

    private static string? GetNamedValue(IReadOnlyList<AsciiDocBlockAttributeList> metadata, string name) {
        for (int index = metadata.Count - 1; index >= 0; index--) {
            string? value = metadata[index].Attributes.GetNamedValue(name);
            if (value != null) return value;
        }
        return null;
    }

    private static bool HasOption(IReadOnlyList<AsciiDocBlockAttributeList> metadata, string option) {
        for (int index = 0; index < metadata.Count; index++) {
            if (metadata[index].Attributes.Options.Any(value => string.Equals(value, option, StringComparison.OrdinalIgnoreCase))) return true;
        }
        return false;
    }

    private static AsciiDocTableFormat ParseFormat(string? value) {
        if (string.Equals(value, "csv", StringComparison.OrdinalIgnoreCase)) return AsciiDocTableFormat.Csv;
        if (string.Equals(value, "tsv", StringComparison.OrdinalIgnoreCase)) return AsciiDocTableFormat.Tsv;
        if (string.Equals(value, "dsv", StringComparison.OrdinalIgnoreCase)) return AsciiDocTableFormat.Dsv;
        return AsciiDocTableFormat.Psv;
    }

    private static string DefaultSeparator(AsciiDocTableFormat format) {
        switch (format) {
            case AsciiDocTableFormat.Csv: return ",";
            case AsciiDocTableFormat.Tsv: return "\t";
            case AsciiDocTableFormat.Dsv: return ":";
            default: return "|";
        }
    }

    private static string? DecodeSeparator(string? value) {
        if (value == null) return null;
        if (string.Equals(value, "\\t", StringComparison.Ordinal)) return "\t";
        return value.Length == 0 ? null : value;
    }

    private static IReadOnlyList<char> ParseColumns(string? value, int maximumColumns) {
        var styles = new List<char>();
        if (string.IsNullOrWhiteSpace(value)) return styles;
        foreach (string part in value!.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)) {
            string specifier = part.Trim();
            int repeat = 1, star = specifier.IndexOf('*');
            if (star > 0 && (!int.TryParse(specifier.Substring(0, star), out repeat) || repeat < 1))
                throw new InvalidDataException("Invalid AsciiDoc table column repetition.");
            if ((long)styles.Count + repeat > maximumColumns) throw AsciiDocDocument.Limit("MaxTableColumnCount", null);
            char style = specifier.Length > 0 && "adehlms".IndexOf(specifier[specifier.Length - 1]) >= 0 ? specifier[specifier.Length - 1] : 'd';
            for (int index = 0; index < repeat; index++) styles.Add(style);
        }
        return styles;
    }
}

internal sealed class AsciiDocTableParseResult {
    internal AsciiDocTableParseResult(AsciiDocSyntaxNode syntax, AsciiDocTable table) {
        Syntax = syntax;
        Table = table;
    }

    internal AsciiDocSyntaxNode Syntax { get; }
    internal AsciiDocTable Table { get; }
}

internal static class AsciiDocTableParser {
    internal static AsciiDocTableParseResult Parse(
        AsciiDocSyntaxFactory factory,
        int start,
        int end,
        AsciiDocTableConfiguration configuration) {
        List<CellDescriptor> descriptors = configuration.Format == AsciiDocTableFormat.Psv
            ? ParsePsv(factory.Source.Text, start, end, configuration.Separator, factory)
            : ParseData(factory.Source.Text, start, end, configuration.Format, configuration.Separator, factory);

        int columns = configuration.ColumnCount ?? InferColumnCount(factory.Source.Text, descriptors, configuration.Format);
        if (columns < 1) columns = Math.Max(1, descriptors.Count);
        if (columns > factory.Options.MaxTableColumnCount) throw AsciiDocDocument.Limit("MaxTableColumnCount", factory.Options.MaxTableColumnCount);
        var cells = new List<AsciiDocTableCell>(descriptors.Count);
        var syntaxNodes = new List<AsciiDocSyntaxNode>(descriptors.Count);
        int logicalRow = 0;
        int logicalColumn = 0;
        var free = new FreeColumns(factory, columns);
        for (int index = 0; index < descriptors.Count; index++) {
            if ((index & 1023) == 0) factory.CancellationToken.ThrowIfCancellationRequested();
            CellDescriptor descriptor = descriptors[index];
            if (configuration.Format != AsciiDocTableFormat.Psv) {
                logicalRow = descriptor.Row;
                logicalColumn = descriptor.Column;
            } else {
                free.MoveToNext(out logicalRow, out logicalColumn);
            }
            AsciiDocSyntaxNode cellSyntax = CreateCellSyntax(factory, descriptor, configuration);
            string leading = factory.Source.Text.Substring(descriptor.Start, descriptor.ContentStart - descriptor.Start);
            string content = factory.Source.Text.Substring(descriptor.ContentStart, descriptor.End - descriptor.ContentStart);
            var cell = new AsciiDocTableCell(
                cellSyntax,
                configuration.Format,
                configuration.Separator,
                leading,
                descriptor.Specifier,
                content,
                logicalRow,
                logicalColumn,
                configuration.ColumnStyles.Count > 0 ? configuration.ColumnStyles[logicalColumn % configuration.ColumnStyles.Count] : 'd');
            if (cell.ColumnSpan > factory.Options.MaxTableSpan || cell.RowSpan > factory.Options.MaxTableSpan)
                throw AsciiDocDocument.Limit("MaxTableSpan", factory.Options.MaxTableSpan);
            cells.Add(cell);
            syntaxNodes.Add(cellSyntax);
            if (configuration.Format == AsciiDocTableFormat.Psv) free.Take(cell.ColumnSpan, cell.RowSpan);
        }

        bool autoHeader = configuration.Header || HasImplicitHeader(factory.Source.Text, cells, columns);
        IReadOnlyList<AsciiDocTableRow> rows = CreateRows(cells, autoHeader, cells.Count == 0 || configuration.Format != AsciiDocTableFormat.Psv ? 0 : free.CountRows());
        AsciiDocSyntaxNode contentSyntax = factory.Node(AsciiDocSyntaxKind.BlockContent, start, end, syntaxNodes);
        string prefix = descriptors.Count == 0
            ? factory.Source.Text.Substring(start, end - start)
            : factory.Source.Text.Substring(start, descriptors[0].Start - start);
        string suffix = descriptors.Count == 0
            ? string.Empty
            : factory.Source.Text.Substring(descriptors[descriptors.Count - 1].End, end - descriptors[descriptors.Count - 1].End);
        var table = new AsciiDocTable(contentSyntax, configuration.Format, configuration.Separator, columns, prefix, suffix, cells, rows);
        return new AsciiDocTableParseResult(contentSyntax, table);
    }

    private static List<CellDescriptor> ParsePsv(string source, int start, int end, string separator, AsciiDocSyntaxFactory factory) {
        System.Threading.CancellationToken token = factory.CancellationToken;
        var starts = new List<CellStart>();
        int lineTextStart = start;
        while (lineTextStart < end && char.IsWhiteSpace(source[lineTextStart]) && source[lineTextStart] != '\r' && source[lineTextStart] != '\n') lineTextStart++;
        for (int index = start; index + separator.Length <= end; index++) {
            if ((index & 1023) == 0) token.ThrowIfCancellationRequested();
            if (source[index] == '\r' || source[index] == '\n') {
                lineTextStart = index + 1;
                while (lineTextStart < end && char.IsWhiteSpace(source[lineTextStart]) && source[lineTextStart] != '\r' && source[lineTextStart] != '\n') lineTextStart++;
            }
            if (!Matches(source, separator, index, end) || IsEscaped(source, index, start)) continue;
            int specifierStart = FindSpecifierStart(source, index, lineTextStart);
            bool atLineStart = specifierStart == lineTextStart;
            bool separated = index == start || char.IsWhiteSpace(source[index - 1])
                || specifierStart > start && char.IsWhiteSpace(source[specifierStart - 1]) && HasSpan(source, specifierStart, index);
            if (!atLineStart && !separated) continue;
            if (specifierStart < index && !IsCellSpecifier(source, specifierStart, index)) {
                if (!separated) continue;
                specifierStart = index;
            }
            factory.ReserveTableCell();
            starts.Add(new CellStart(specifierStart, index, index + separator.Length));
            index += separator.Length - 1;
        }

        var descriptors = new List<CellDescriptor>(starts.Count);
        for (int index = 0; index < starts.Count; index++) {
            CellStart cell = starts[index];
            int cellEnd = index + 1 < starts.Count ? starts[index + 1].Start : end;
            string specifier = source.Substring(cell.Start, cell.SeparatorStart - cell.Start);
            descriptors.Add(new CellDescriptor(cell.Start, cell.ContentStart, cellEnd, specifier, -1, -1, cell.SeparatorStart));
        }
        return descriptors;
    }

    private static List<CellDescriptor> ParseData(
        string source,
        int start,
        int end,
        AsciiDocTableFormat format,
        string separator,
        AsciiDocSyntaxFactory factory) {
        System.Threading.CancellationToken token = factory.CancellationToken;
        var descriptors = new List<CellDescriptor>();
        int leadingStart = start;
        int contentStart = start;
        int leadingSeparatorStart = -1;
        int row = 0;
        int column = 0;
        bool quoted = false;
        int index = start;
        while (index < end) {
            if ((index & 1023) == 0) token.ThrowIfCancellationRequested();
            char current = source[index];
            if ((format == AsciiDocTableFormat.Csv || format == AsciiDocTableFormat.Tsv) && current == '"') {
                if (quoted && index + 1 < end && source[index + 1] == '"') { index += 2; continue; }
                quoted = !quoted;
                index++;
                continue;
            }
            if (format == AsciiDocTableFormat.Dsv && current == '\\') { index += Math.Min(2, end - index); continue; }
            if (!quoted && Matches(source, separator, index, end)) {
                factory.ReserveTableCell();
                descriptors.Add(new CellDescriptor(leadingStart, contentStart, index, string.Empty, row, column++, leadingSeparatorStart));
                leadingStart = index;
                leadingSeparatorStart = index;
                index += separator.Length;
                contentStart = index;
                continue;
            }
            if (!quoted && (current == '\r' || current == '\n')) {
                int lineEnd = index;
                int endingLength = current == '\r' && index + 1 < end && source[index + 1] == '\n' ? 2 : 1;
                bool hasRowContent = column > 0 || !string.IsNullOrWhiteSpace(source.Substring(contentStart, lineEnd - contentStart));
                if (hasRowContent) {
                    factory.ReserveTableCell();
                    descriptors.Add(new CellDescriptor(leadingStart, contentStart, lineEnd, string.Empty, row, column, leadingSeparatorStart));
                    row++;
                }
                column = 0;
                leadingStart = index;
                leadingSeparatorStart = -1;
                index += endingLength;
                contentStart = index;
                continue;
            }
            index++;
        }
        if (column > 0 || contentStart < end) {
            factory.ReserveTableCell();
            descriptors.Add(new CellDescriptor(leadingStart, contentStart, end, string.Empty, row, column, leadingSeparatorStart));
        }
        return descriptors;
    }

    private static AsciiDocSyntaxNode CreateCellSyntax(
        AsciiDocSyntaxFactory factory,
        CellDescriptor descriptor,
        AsciiDocTableConfiguration configuration) {
        var children = new List<AsciiDocSyntaxNode>();
        if (descriptor.Specifier.Length > 0) {
            children.Add(factory.Node(AsciiDocSyntaxKind.TableCellSpecifier, descriptor.Start, descriptor.SeparatorStart));
        }
        if (descriptor.SeparatorStart >= descriptor.Start) {
            children.Add(factory.Node(
                AsciiDocSyntaxKind.TableCellSeparator,
                descriptor.SeparatorStart,
                descriptor.SeparatorStart + configuration.Separator.Length));
        }
        if (descriptor.ContentStart < descriptor.End) {
            children.Add(factory.Node(AsciiDocSyntaxKind.TableCellContent, descriptor.ContentStart, descriptor.End));
        }
        return factory.Node(AsciiDocSyntaxKind.TableCell, descriptor.Start, descriptor.End, children);
    }

    private static IReadOnlyList<AsciiDocTableRow> CreateRows(IReadOnlyList<AsciiDocTableCell> cells, bool header, int rowCount) {
        var groups = cells.GroupBy(static cell => cell.RowIndex).OrderBy(static group => group.Key);
        var rows = new List<AsciiDocTableRow>();
        foreach (IGrouping<int, AsciiDocTableCell> group in groups) {
            AddCoveredRows(group.Key);
            rows.Add(new AsciiDocTableRow(group.Key, header && group.Key == 0, group.ToArray()));
        }
        AddCoveredRows(rowCount);
        return rows;

        // Rows that cells from above cover completely.
        void AddCoveredRows(int end) {
            while (rows.Count < end) rows.Add(new AsciiDocTableRow(rows.Count, false, Array.Empty<AsciiDocTableCell>()));
        }
    }

    private static int InferColumnCount(string source, IReadOnlyList<CellDescriptor> cells, AsciiDocTableFormat format) {
        if (cells.Count == 0) return 0;
        if (format != AsciiDocTableFormat.Psv) {
            return cells.GroupBy(static cell => cell.Row).Max(static group => group.Count());
        }
        int firstLineEnd = cells[0].SeparatorStart;
        while (firstLineEnd < source.Length && source[firstLineEnd] != '\r' && source[firstLineEnd] != '\n') firstLineEnd++;
        int count = 0;
        for (int index = 0; index < cells.Count; index++) {
            if (cells[index].SeparatorStart >= firstLineEnd) break;
            count++;
        }
        return count;
    }

    private static bool HasImplicitHeader(string source, IReadOnlyList<AsciiDocTableCell> cells, int columns) {
        if (cells.Count <= columns || columns < 1) return false;
        AsciiDocTableCell last = cells[Math.Min(columns, cells.Count) - 1];
        string original = last.Syntax.OriginalText;
        return original.EndsWith("\n\n", StringComparison.Ordinal) ||
               original.EndsWith("\r\r", StringComparison.Ordinal) ||
               original.EndsWith("\r\n\r\n", StringComparison.Ordinal);
    }

    private static int FindSpecifierStart(string source, int separator, int lineStart) {
        int start = separator;
        while (start > lineStart && IsSpecifierCharacter(source[start - 1])) start--;
        return start;
    }

    private static bool IsCellSpecifier(string source, int start, int end) {
        if (end <= start) return false;
        for (int index = start; index < end; index++) {
            if (!IsSpecifierCharacter(source[index])) return false;
        }
        return true;
    }

    // Behind text on the same line, a specifier has to start with a span. Letters alone are text, and repeated cells are not supported.
    private static bool HasSpan(string source, int start, int end) {
        int index = start;
        while (index < end && (char.IsDigit(source[index]) || source[index] == '.')) index++;
        if (index == start || index == end || source[index] != '+' || !char.IsDigit(source[index - 1])) return false;
        index++;
        // Only an alignment and a style can follow, so "1+2" is text.
        if (index < end && source[index] is '<' or '>' or '^') index++;
        if (index + 1 < end && source[index] == '.' && source[index + 1] is '<' or '>' or '^') index += 2;
        if (index < end && char.IsLetter(source[index])) index++;
        return index == end;
    }

    private static bool IsSpecifierCharacter(char value) =>
        char.IsDigit(value) || value == '.' || value == '+' || value == '*' ||
        value == '<' || value == '>' || value == '^' ||
        value == 'a' || value == 'd' || value == 'e' || value == 'h' || value == 'l' || value == 'm' || value == 's' || value == 'v';

    private static bool Matches(string source, string token, int index, int end) {
        if (token.Length == 0 || index + token.Length > end) return false;
        for (int offset = 0; offset < token.Length; offset++) {
            if (source[index + offset] != token[offset]) return false;
        }
        return true;
    }

    private static bool IsEscaped(string source, int index, int rangeStart) {
        int slashes = 0;
        for (int current = index - 1; current >= rangeStart && source[current] == '\\'; current--) slashes++;
        return slashes % 2 != 0;
    }

    /// <summary>
    /// Finds the place of each cell beside the merged cells above it. Only the free columns of a row are kept, as ranges, so
    /// that the work follows the number of cells and not the number of columns they cover.
    /// </summary>
    private sealed class FreeColumns {
        private readonly AsciiDocSyntaxFactory _factory;
        // Columns that become free again, by the row where they do.
        private readonly Dictionary<int, List<(int Start, int End)>> _released = new();
        private List<(int Start, int End)> _current;
        private List<(int Start, int End)> _next = new();
        private readonly int _columns;
        private int _range;
        private int _row;
        private int _column;

        internal FreeColumns(AsciiDocSyntaxFactory factory, int columns) {
            _factory = factory;
            _columns = columns;
            _current = new List<(int Start, int End)> { (0, columns) };
        }

        internal void MoveToNext(out int row, out int column) {
            while (_range == _current.Count) StartRow();
            row = _row;
            column = _column = Math.Max(_column, _current[_range].Start);
        }

        /// <summary>Places a cell at the last position of <see cref="MoveToNext"/>. It ends at the first covered column.</summary>
        internal void Take(int columnSpan, int rowSpan) {
            int end = (int)Math.Min(_current[_range].End, (long)_column + columnSpan);
            if (rowSpan > 1) {
                int releaseRow = checked(_row + rowSpan);
                if (!_released.TryGetValue(releaseRow, out List<(int Start, int End)>? released)) _released[releaseRow] = released = new();
                released.Add((_column, end));
            } else {
                Append(_next, (_column, end));
            }
            _column = end;
            if (end == _current[_range].End) _range++;
        }

        /// <summary>The rows of the table after its last cell, with the rows below it that merged cells cover completely.</summary>
        internal int CountRows() {
            while (_range == _current.Count) {
                StartRow();
                if (_current.Count > 0) return _row;
            }
            return _row + 1;
        }

        private void StartRow() {
            StartNextRow();
            if (_current.Count > 0) return;
            // A row without cells of its own counts with all its columns, because other formats write them.
            _factory.CancellationToken.ThrowIfCancellationRequested();
            _factory.ReserveTableCell(_columns);
        }

        private void StartNextRow() {
            _row++;
            _column = _range = 0;
            List<(int Start, int End)> kept = _next;
            _next = _current;
            _next.Clear();
            _current = kept;
            if (!_released.TryGetValue(_row, out List<(int Start, int End)>? released)) return;
            _released.Remove(_row);
            released.Sort();
            var merged = new List<(int Start, int End)>(kept.Count + released.Count);
            for (int left = 0, right = 0; left < kept.Count || right < released.Count;) {
                Append(merged, right == released.Count || left < kept.Count && kept[left].Start < released[right].Start ? kept[left++] : released[right++]);
            }
            _current = merged;
        }

        private static void Append(List<(int Start, int End)> ranges, (int Start, int End) range) {
            if (ranges.Count > 0 && ranges[ranges.Count - 1].End == range.Start) ranges[ranges.Count - 1] = (ranges[ranges.Count - 1].Start, range.End);
            else ranges.Add(range);
        }
    }

    private readonly struct CellStart {
        internal CellStart(int start, int separatorStart, int contentStart) {
            Start = start;
            SeparatorStart = separatorStart;
            ContentStart = contentStart;
        }
        internal int Start { get; }
        internal int SeparatorStart { get; }
        internal int ContentStart { get; }
    }

    private readonly struct CellDescriptor {
        internal CellDescriptor(int start, int contentStart, int end, string specifier, int row, int column, int separatorStart) {
            Start = start;
            ContentStart = contentStart;
            End = end;
            Specifier = specifier;
            Row = row;
            Column = column;
            SeparatorStart = separatorStart;
        }
        internal int Start { get; }
        internal int ContentStart { get; }
        internal int End { get; }
        internal string Specifier { get; }
        internal int Row { get; }
        internal int Column { get; }
        internal int SeparatorStart { get; }
    }
}
