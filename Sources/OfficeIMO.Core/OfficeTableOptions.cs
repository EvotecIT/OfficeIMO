namespace OfficeIMO;

/// <summary>Shared options for projecting typed rows into an editable native table.</summary>
[PowerForge.Fluent.Fluent]
public class OfficeTableOptions {
    /// <summary>Includes a first row containing the selected member names. Defaults to true.</summary>
    public bool IncludeHeaderRow { get; set; } = true;

    /// <summary>Optional native table name or identity, such as an Excel table name, a PowerPoint graphic-frame name or a Word table title. It is not rendered as visible text.</summary>
    public string? Name { get; set; }

    /// <summary>Optional visible caption text shown with the table. Formats that have no visible table caption reject a non-null value.</summary>
    public string? Caption { get; set; }

    /// <summary>Optional member names to include, matched without regard to case.</summary>
    public ISet<string> Include { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Member names to exclude, matched without regard to case.</summary>
    public ISet<string> Exclude { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Member names to place first. Remaining columns keep their discovery order.</summary>
    public IList<string> Order { get; } = new List<string>();

    /// <summary>Display headers keyed by the original member name.</summary>
    public IDictionary<string, string> HeaderRenames { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Column alignments in output order. A null entry keeps the format's default alignment.</summary>
    [PowerForge.Fluent.Child("ColumnAlignment")]
    public IList<OfficeAlignment?> Alignments { get; } = new List<OfficeAlignment?>();

    /// <summary>Cell formatters keyed by the original member name. Formatter failures propagate to the caller.</summary>
    public IDictionary<string, Func<object?, string>> Formatters { get; } = new Dictionary<string, Func<object?, string>>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Transforms headers that have no explicit entry in <see cref="HeaderRenames"/>.</summary>
    public Func<string, string>? HeaderTransform { get; set; }
}
