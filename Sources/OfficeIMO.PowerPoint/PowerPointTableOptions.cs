namespace OfficeIMO.PowerPoint;

/// <summary>Placement and style of a new PowerPoint table, with the shared row projection options.</summary>
/// <remarks>
///     Omitted geometry uses the content frame below the slide title. PowerPoint tables have no visible caption, so a
///     non-null <see cref="OfficeTableOptions.Caption"/> throws <see cref="NotSupportedException"/>.
/// </remarks>
public sealed class PowerPointTableOptions : OfficeTableOptions {
    /// <summary>Distance of the table from the left edge of the slide.</summary>
    public OfficeLength? Left { get; set; }

    /// <summary>Distance of the table from the top edge of the slide.</summary>
    public OfficeLength? Top { get; set; }

    /// <summary>Table width.</summary>
    public OfficeLength? Width { get; set; }

    /// <summary>Table height.</summary>
    public OfficeLength? Height { get; set; }

    /// <summary>Table style name or style id from the presentation's table styles; null keeps the default style.</summary>
    public string? Style { get; set; }

    /// <summary>Formats the first row as a header row; null keeps the style default.</summary>
    public bool? FirstRow { get; set; }

    /// <summary>Formats the last row as a total row; null keeps the style default.</summary>
    public bool? LastRow { get; set; }

    /// <summary>Formats the first column; null keeps the style default.</summary>
    public bool? FirstColumn { get; set; }

    /// <summary>Formats the last column; null keeps the style default.</summary>
    public bool? LastColumn { get; set; }

    /// <summary>Shades alternate rows; null keeps the style default.</summary>
    public bool? BandedRows { get; set; }

    /// <summary>Shades alternate columns; null keeps the style default.</summary>
    public bool? BandedColumns { get; set; }
}
