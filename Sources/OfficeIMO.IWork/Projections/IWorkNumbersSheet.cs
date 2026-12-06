namespace OfficeIMO.IWork;

/// <summary>One Numbers drawable retained in sheet source order.</summary>
public sealed class IWorkNumbersDrawable {
    internal IWorkNumbersDrawable(IWorkTable table) {
        Kind = IWorkNumbersDrawableKind.Table;
        Table = table;
        SourceIdentity = table.SourceIdentity;
    }

    internal IWorkNumbersDrawable(string textBox, IWorkObjectIdentity? sourceIdentity = null) {
        Kind = IWorkNumbersDrawableKind.TextBox;
        TextBox = textBox;
        SourceIdentity = sourceIdentity;
    }

    internal IWorkNumbersDrawable(IWorkNumbersChart chart) {
        Kind = IWorkNumbersDrawableKind.Chart;
        Chart = chart;
        SourceIdentity = chart.SourceIdentity;
    }

    /// <summary>Gets the drawable kind.</summary>
    public IWorkNumbersDrawableKind Kind { get; }
    /// <summary>Gets the table when <see cref="Kind"/> is <see cref="IWorkNumbersDrawableKind.Table"/>.</summary>
    public IWorkTable? Table { get; }
    /// <summary>Gets the text when <see cref="Kind"/> is <see cref="IWorkNumbersDrawableKind.TextBox"/>.</summary>
    public string? TextBox { get; }
    /// <summary>Gets the chart when <see cref="Kind"/> is <see cref="IWorkNumbersDrawableKind.Chart"/>.</summary>
    public IWorkNumbersChart? Chart { get; }
    /// <summary>Gets the native identity of this projected content.</summary>
    public IWorkObjectIdentity? SourceIdentity { get; }
}

/// <summary>One Numbers sheet and its semantic drawables.</summary>
public sealed class IWorkNumbersSheet {
    internal IWorkNumbersSheet(string name, IReadOnlyList<IWorkTable> tables,
        IReadOnlyList<string> textBoxes, IReadOnlyList<IWorkNumbersDrawable>? drawables = null,
        IWorkObjectIdentity? sourceIdentity = null) {
        Name = name;
        SourceIdentity = sourceIdentity;
        Tables = System.Array.AsReadOnly(tables.ToArray());
        TextBoxes = System.Array.AsReadOnly(textBoxes.ToArray());
        IEnumerable<IWorkNumbersDrawable> ordered = drawables
            ?? textBoxes.Select(text => new IWorkNumbersDrawable(text))
                .Concat(tables.Select(table => new IWorkNumbersDrawable(table)));
        Drawables = System.Array.AsReadOnly(ordered.ToArray());
        Charts = System.Array.AsReadOnly(Drawables.Where(drawable => drawable.Chart != null)
            .Select(drawable => drawable.Chart!).ToArray());
    }

    /// <summary>Gets the source sheet name.</summary>
    public string Name { get; }
    /// <summary>Gets the native sheet identity.</summary>
    public IWorkObjectIdentity? SourceIdentity { get; }
    /// <summary>Gets tables in drawable order.</summary>
    public IReadOnlyList<IWorkTable> Tables { get; }
    /// <summary>Gets text-box content in drawable order.</summary>
    public IReadOnlyList<string> TextBoxes { get; }
    /// <summary>Gets qualified linked charts in drawable order.</summary>
    public IReadOnlyList<IWorkNumbersChart> Charts { get; }
    /// <summary>Gets tables, text boxes and qualified charts in their shared source order.</summary>
    public IReadOnlyList<IWorkNumbersDrawable> Drawables { get; }
}
