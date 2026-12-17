using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    /// <summary>
    /// Creates a presentation associated with <paramref name="path"/> and composes its slides with the scoped DSL.
    /// </summary>
    /// <param name="path">Destination associated with the presentation, written on <see cref="Save(PowerPointSaveOptions?, System.Threading.CancellationToken)"/>.</param>
    /// <param name="compose">Builds the content through the presentation's scope: slides, titles, text boxes, tables and charts.</param>
    /// <param name="options">Creation and persistence options.</param>
    /// <returns>The composed presentation. Saving it stays a separate call, as with every other way of building a presentation.</returns>
    /// <example>
    /// <code>
    /// using PowerPointDocument deck = PowerPointDocument.Create("Regions.pptx", p => p
    ///     .Slide(s => s.Title("Weekly service status").Subtitle("Three regions").Notes(n => n.Text("Lead with West.")))
    ///     .Slide(s => s.Title("Open items").Bullets("North leads", "West is recovering")));
    /// deck.Save();
    /// </code>
    /// </example>
#pragma warning disable RS0026 // Same optional options parameter as the other Create overloads; compose is required, so no call is ambiguous.
    public static PowerPointDocument Create(string path, Action<PowerPointDocumentScope> compose, PowerPointCreateOptions? options = null) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(compose);
        return ComposeNew(Create(path, options), compose);
    }

    /// <summary>Composes a document for a caller-owned stream. Call Save to write the document.</summary>
#pragma warning disable RS0026 // The compose callback is required.
    public static PowerPointDocument Create(System.IO.Stream stream, Action<PowerPointDocumentScope> compose, PowerPointCreateOptions? options = null) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(compose);
        return ComposeNew(Create(stream, options), compose);
    }

    private static PowerPointDocument ComposeNew(PowerPointDocument document, Action<PowerPointDocumentScope> compose) {
        try {
            compose(new PowerPointDocumentScope(document));
        } catch {
            // The caller never receives the document, so release it here without writing the partial content.
            document.DiscardWithoutSaving();
            throw;
        }
        return document;
    }
}

// Hand-written keywords next to the ones generated from [FluentScope]: a slide or paragraph composed only by its callback,
// the typed table keyword, which has to repeat the trimming annotation of the method it calls, and the table builder.

public sealed partial class PowerPointDocumentScope {
    /// <summary>Adds a slide with the first master's first layout and composes it.</summary>
    /// <param name="configure">Adds the slide's title, text, tables and charts.</param>
    /// <returns>The same scope.</returns>
    public PowerPointDocumentScope Slide(Action<PowerPointSlideScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new PowerPointSlideScope(Model.AddSlide()));
        return this;
    }
}

public sealed partial class PowerPointSlideScope {
    /// <summary>Adds a bulleted list, placed in the slide's content area below the title.</summary>
    /// <param name="bullets">Text of each bullet.</param>
    /// <returns>The same scope.</returns>
    public PowerPointSlideScope List(params string[] bullets) {
        Model.AddList(bullets);
        return this;
    }

    /// <summary>Adds a table composed row by row, placed in the slide's content area.</summary>
    /// <param name="compose">Sets the columns, header and rows.</param>
    /// <returns>The same scope.</returns>
    public PowerPointSlideScope Table(Action<PowerPointTableBuilder> compose) {
        PowerPointTableBuilder.Compose(compose, (rows, columns) => Model.AddTable(rows, columns));
        return this;
    }

    /// <summary>Adds a table from typed rows, with columns from the public properties and fields of <typeparamref name="T"/>.</summary>
    /// <typeparam name="T">Row type.</typeparam>
    /// <param name="rows">Rows to write.</param>
    /// <param name="options">Column selection, ordering, header, formatting and name options.</param>
    /// <param name="configure">Edits the created table.</param>
    /// <returns>The same scope.</returns>
    public PowerPointSlideScope Table<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(
        IEnumerable<T> rows, OfficeTableOptions? options = null, Action<PowerPointTableScope>? configure = null) {
        PowerPointTable table = Model.AddTable(rows, options);
        configure?.Invoke(new PowerPointTableScope(table));
        return this;
    }
}

public sealed partial class PowerPointTextBoxScope {
    /// <summary>Adds a paragraph to the text box.</summary>
    /// <param name="text">Paragraph text.</param>
    /// <param name="configure">Adds runs and formats the paragraph.</param>
    /// <returns>The same scope.</returns>
    public PowerPointTextBoxScope Paragraph(string text, Action<PowerPointParagraphScope>? configure = null) {
        PowerPointParagraph paragraph = Model.AddParagraph(text);
        configure?.Invoke(new PowerPointParagraphScope(paragraph));
        return this;
    }

    /// <summary>Adds an empty paragraph to the text box and composes it.</summary>
    /// <param name="configure">Adds runs and formats the paragraph.</param>
    /// <returns>The same scope.</returns>
    public PowerPointTextBoxScope Paragraph(Action<PowerPointParagraphScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new PowerPointParagraphScope(Model.AddParagraph()));
        return this;
    }
}

/// <summary>
/// Collects the header and rows of a table, so the <c>Table(t => ...)</c> keyword can create the table at its final
/// size and then configure each cell through its scope.
/// </summary>
public sealed class PowerPointTableBuilder {
    private readonly List<PowerPointTableRowBuilder> _rows = new();
    private readonly List<Action<PowerPointTableScope>> _configure = new();
    private PowerPointTableRowBuilder? _header;
    private int _columns;

    internal PowerPointTableBuilder() {
    }

    /// <summary>Sets the minimum number of columns. The table is as wide as this or its widest row, whichever is more.</summary>
    /// <param name="count">Minimum number of columns, at least one.</param>
    /// <returns>The same builder.</returns>
    public PowerPointTableBuilder Columns(int count) {
        if (count < 1) throw new ArgumentOutOfRangeException(nameof(count), count, "A table needs at least one column.");
        _columns = count;
        return this;
    }

    /// <summary>Sets the header row, which gets the table style's header formatting.</summary>
    /// <param name="cells">Header texts, one per column.</param>
    /// <returns>The same builder.</returns>
    public PowerPointTableBuilder Header(params string[] cells) {
        _header = PowerPointTableRowBuilder.Of(cells);
        return this;
    }

    /// <summary>Sets the header row, with a scope for each header cell.</summary>
    /// <param name="row">Adds the header cells.</param>
    /// <returns>The same builder.</returns>
    public PowerPointTableBuilder Header(Action<PowerPointTableRowBuilder> row) {
        _header = PowerPointTableRowBuilder.Of(row);
        return this;
    }

    /// <summary>Adds a row of plain texts.</summary>
    /// <param name="cells">Cell texts, one per column.</param>
    /// <returns>The same builder.</returns>
    public PowerPointTableBuilder Row(params string[] cells) {
        _rows.Add(PowerPointTableRowBuilder.Of(cells));
        return this;
    }

    /// <summary>Adds a row whose cells are configured through their scopes.</summary>
    /// <param name="row">Adds the row's cells.</param>
    /// <returns>The same builder.</returns>
    public PowerPointTableBuilder Row(Action<PowerPointTableRowBuilder> row) {
        _rows.Add(PowerPointTableRowBuilder.Of(row));
        return this;
    }

    /// <summary>Configures the created table after its cells are filled: style, position, column widths.</summary>
    /// <param name="configure">Edits the table through its scope.</param>
    /// <returns>The same builder.</returns>
    public PowerPointTableBuilder Configure(Action<PowerPointTableScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        _configure.Add(configure);
        return this;
    }

    internal static PowerPointTable Compose(Action<PowerPointTableBuilder> compose, Func<int, int, PowerPointTable> create) {
        ArgumentNullException.ThrowIfNull(compose);
        var builder = new PowerPointTableBuilder();
        compose(builder);
        return builder.Build(create);
    }

    private PowerPointTable Build(Func<int, int, PowerPointTable> create) {
        int columns = _columns;
        if (_header != null) columns = Math.Max(columns, _header.Cells.Count);
        foreach (PowerPointTableRowBuilder row in _rows) columns = Math.Max(columns, row.Cells.Count);
        int rowCount = _rows.Count + (_header != null ? 1 : 0);
        if (rowCount == 0 || columns == 0) throw new InvalidOperationException("Add a header or at least one row with a cell before the table is created.");

        _header?.Seal();
        foreach (PowerPointTableRowBuilder row in _rows) row.Seal();

        PowerPointTable table = create(rowCount, columns);
        table.FirstRow = _header != null;
        int rowIndex = 0;
        if (_header != null) Fill(table, rowIndex++, _header);
        foreach (PowerPointTableRowBuilder row in _rows) Fill(table, rowIndex++, row);

        if (_configure.Count > 0) {
            var scope = new PowerPointTableScope(table);
            foreach (Action<PowerPointTableScope> configure in _configure) configure(scope);
        }
        return table;
    }

    private static void Fill(PowerPointTable table, int rowIndex, PowerPointTableRowBuilder source) {
        for (int i = 0; i < source.Cells.Count; i++) {
            (string text, Action<PowerPointTableCellScope>? configure) = source.Cells[i];
            PowerPointTableCell cell = table.GetCell(rowIndex, i);
            if (text.Length > 0) cell.Text = text;
            configure?.Invoke(new PowerPointTableCellScope(cell));
        }
    }
}

/// <summary>Collects the cells of one row for <see cref="PowerPointTableBuilder"/>.</summary>
public sealed class PowerPointTableRowBuilder {
    internal List<(string Text, Action<PowerPointTableCellScope>? Configure)> Cells { get; } = new();
    private bool _sealed;

    internal PowerPointTableRowBuilder() {
    }

    // Rows are sealed before the table is created, so a cell callback that captured a row builder can't widen a filled row.
    internal void Seal() => _sealed = true;

    private void EnsureOpen() {
        if (_sealed) throw new InvalidOperationException("The table is already being filled at its final size. Add every cell before the table is created, not from a cell callback.");
    }

    /// <summary>Adds a cell with text, optionally configured through its scope once the table exists.</summary>
    /// <param name="text">Cell text.</param>
    /// <param name="configure">Edits the cell: fill, borders, more text.</param>
    /// <returns>The same row builder.</returns>
    public PowerPointTableRowBuilder Cell(string text, Action<PowerPointTableCellScope>? configure = null) {
        ArgumentNullException.ThrowIfNull(text);
        EnsureOpen();
        Cells.Add((text, configure));
        return this;
    }

    /// <summary>Adds a cell configured through its scope once the table exists.</summary>
    /// <param name="configure">Fills and formats the cell.</param>
    /// <returns>The same row builder.</returns>
    public PowerPointTableRowBuilder Cell(Action<PowerPointTableCellScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        EnsureOpen();
        Cells.Add((string.Empty, configure));
        return this;
    }

    internal static PowerPointTableRowBuilder Of(string[] cells) {
        ArgumentNullException.ThrowIfNull(cells);
        var row = new PowerPointTableRowBuilder();
        foreach (string cell in cells) row.Cell(cell);
        return row;
    }

    internal static PowerPointTableRowBuilder Of(Action<PowerPointTableRowBuilder> compose) {
        ArgumentNullException.ThrowIfNull(compose);
        var row = new PowerPointTableRowBuilder();
        compose(row);
        return row;
    }
}
