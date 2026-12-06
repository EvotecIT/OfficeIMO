namespace OfficeIMO.Word;

/// <summary>
/// Collects the header and rows of a table, so the <c>Table(t => ...)</c> keyword can create the table at its final
/// size and then configure each cell through its scope.
/// </summary>
public sealed class WordTableBuilder {
    private readonly List<WordTableRowBuilder> _rows = new();
    private readonly List<Action<WordTableScope>> _configure = new();
    private WordTableRowBuilder? _header;
    private int _columns;
    private WordTableStyle _style = WordTableStyle.TableGrid;

    internal WordTableBuilder() {
    }

    /// <summary>Sets the minimum number of columns. The table is as wide as this or its widest row, whichever is more.</summary>
    /// <param name="count">Minimum number of columns, at least one.</param>
    /// <returns>The same builder.</returns>
    public WordTableBuilder Columns(int count) {
        if (count < 1) throw new ArgumentOutOfRangeException(nameof(count), count, "A table needs at least one column.");
        _columns = count;
        return this;
    }

    /// <summary>Sets the table style.</summary>
    /// <param name="style">Built-in table style.</param>
    /// <returns>The same builder.</returns>
    public WordTableBuilder Style(WordTableStyle style) {
        _style = style;
        return this;
    }

    /// <summary>Sets the header row, which repeats at the top of each page and gets the style's first-row formatting.</summary>
    /// <param name="cells">Header texts, one per column.</param>
    /// <returns>The same builder.</returns>
    public WordTableBuilder Header(params string[] cells) {
        _header = RowOf(cells);
        return this;
    }

    /// <summary>Sets the header row, with a scope for each header cell.</summary>
    /// <param name="row">Adds the header cells.</param>
    /// <returns>The same builder.</returns>
    public WordTableBuilder Header(Action<WordTableRowBuilder> row) {
        _header = RowOf(row);
        return this;
    }

    /// <summary>Adds a row of plain texts.</summary>
    /// <param name="cells">Cell texts, one per column.</param>
    /// <returns>The same builder.</returns>
    public WordTableBuilder Row(params string[] cells) {
        _rows.Add(RowOf(cells));
        return this;
    }

    /// <summary>Adds a row whose cells are configured through their scopes.</summary>
    /// <param name="row">Adds the row's cells.</param>
    /// <returns>The same builder.</returns>
    public WordTableBuilder Row(Action<WordTableRowBuilder> row) {
        _rows.Add(RowOf(row));
        return this;
    }

    /// <summary>Configures the created table after its cells are filled: width, borders, alignment, title.</summary>
    /// <param name="configure">Edits the table through its scope.</param>
    /// <returns>The same builder.</returns>
    public WordTableBuilder Configure(Action<WordTableScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        _configure.Add(configure);
        return this;
    }

    /// <summary>Runs <paramref name="compose"/> on a new builder and creates the table with <paramref name="create"/>.</summary>
    internal static WordTable Compose(Action<WordTableBuilder> compose, Func<int, int, WordTableStyle, WordTable> create) {
        ArgumentNullException.ThrowIfNull(compose);
        var builder = new WordTableBuilder();
        compose(builder);
        return builder.Build(create);
    }

    private WordTable Build(Func<int, int, WordTableStyle, WordTable> create) {
        int columns = _columns;
        if (_header != null) columns = Math.Max(columns, _header.Cells.Count);
        foreach (WordTableRowBuilder row in _rows) columns = Math.Max(columns, row.Cells.Count);
        int rowCount = _rows.Count + (_header != null ? 1 : 0);
        if (rowCount == 0 || columns == 0) throw new InvalidOperationException("Add a header or at least one row with a cell before the table is created.");
        _header?.Seal();
        foreach (WordTableRowBuilder row in _rows) row.Seal();

        WordTable table = create(rowCount, columns, _style);
        // WordTable.Rows builds a new list on every read, so read it once.
        IReadOnlyList<WordTableRow> tableRows = table.Rows;
        int rowIndex = 0;
        if (_header != null) {
            Fill(tableRows[0], _header);
            tableRows[0].RepeatHeaderRowAtTheTopOfEachPage = true;
            rowIndex = 1;
        }
        table.ConditionalFormattingFirstRow = _header != null;
        foreach (WordTableRowBuilder row in _rows) Fill(tableRows[rowIndex++], row);

        if (_configure.Count > 0) {
            var scope = new WordTableScope(table);
            foreach (Action<WordTableScope> configure in _configure) configure(scope);
        }
        return table;
    }

    private static WordTableRowBuilder RowOf(string[] cells) {
        ArgumentNullException.ThrowIfNull(cells);
        var row = new WordTableRowBuilder();
        foreach (string cell in cells) row.Cell(cell);
        return row;
    }

    private static WordTableRowBuilder RowOf(Action<WordTableRowBuilder> compose) {
        ArgumentNullException.ThrowIfNull(compose);
        var row = new WordTableRowBuilder();
        compose(row);
        return row;
    }

    private static void Fill(WordTableRow row, WordTableRowBuilder source) {
        IReadOnlyList<WordTableCell> cells = row.Cells;
        for (int i = 0; i < source.Cells.Count; i++) {
            (string text, Action<WordTableCellScope>? configure) = source.Cells[i];
            WordTableCell cell = cells[i];
            if (text.Length > 0) cell.Paragraphs[0].Text = text;
            configure?.Invoke(new WordTableCellScope(cell));
        }
    }
}

/// <summary>Collects the cells of one row for <see cref="WordTableBuilder"/>.</summary>
public sealed class WordTableRowBuilder {
    internal List<(string Text, Action<WordTableCellScope>? Configure)> Cells { get; } = new();
    private bool _sealed;

    internal WordTableRowBuilder() {
    }

    // Rows are sealed before the table is created, so a cell callback that captured a row builder can't widen a filled row.
    internal void Seal() => _sealed = true;

    private void EnsureOpen() {
        if (_sealed) throw new InvalidOperationException("The table is already being filled at its final size. Add every cell before the table is created, not from a cell callback.");
    }

    /// <summary>Adds a cell with text, optionally configured through its scope once the table exists.</summary>
    /// <param name="text">Cell text.</param>
    /// <param name="configure">Edits the cell: shading, borders, more paragraphs.</param>
    /// <returns>The same row builder.</returns>
    public WordTableRowBuilder Cell(string text, Action<WordTableCellScope>? configure = null) {
        ArgumentNullException.ThrowIfNull(text);
        EnsureOpen();
        Cells.Add((text, configure));
        return this;
    }

    /// <summary>Adds a cell configured through its scope once the table exists.</summary>
    /// <param name="configure">Fills and formats the cell.</param>
    /// <returns>The same row builder.</returns>
    public WordTableRowBuilder Cell(Action<WordTableCellScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        EnsureOpen();
        Cells.Add((string.Empty, configure));
        return this;
    }
}
