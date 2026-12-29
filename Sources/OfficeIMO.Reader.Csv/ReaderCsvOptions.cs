namespace OfficeIMO.Reader.Csv;

/// <summary>
/// Options for CSV/TSV adapter behavior.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderCsvOptions {
    /// <summary>
    /// Field delimiter. Null, the default, uses the delimiter named by a leading <c>sep=;</c> line, otherwise the one
    /// that fits the first records: comma, semicolon, pipe or tab. TSV files use the tab.
    /// </summary>
    public char? Delimiter { get; set; }

    /// <summary>
    /// Maximum columns accepted from one CSV record. Default: 4,096.
    /// </summary>
    public int MaxColumns { get; set; } = 4_096;

    /// <summary>
    /// Rows per emitted chunk.
    /// </summary>
    public int ChunkRows { get; set; } = 200;

    /// <summary>
    /// Treat first row as headers.
    /// </summary>
    public bool HasHeaderRow { get; set; } = true;

    /// <summary>
    /// Include markdown table previews in emitted chunks.
    /// </summary>
    public bool IncludeMarkdown { get; set; } = true;
}
