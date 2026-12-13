namespace OfficeIMO.Word.OpenDocument;

/// <summary>Controls optional content transferred by the Word/OpenDocument adapter.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> decides what happens to content the target format cannot hold, approximations included.
/// <see cref="OfficeOutputOptions.FileConflict"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply when the call writes a file or
/// stream. The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
public sealed class WordOpenDocumentConversionOptions : OfficeOutputOptions {
    /// <summary>Copy embedded inline images when their bytes are available.</summary>
    public bool IncludeImages { get; set; } = true;
    /// <summary>Maximum aggregate image bytes copied into one Word document; further images are reported as skipped.</summary>
    public long MaxTotalImageBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Copy default headers and footers.</summary>
    public bool IncludeHeadersAndFooters { get; set; } = true;
    /// <summary>Maximum logical rows in one ODT table, checked before conversion.</summary>
    public int MaxTableRows { get; set; } = 4096;
    /// <summary>Maximum logical columns in one ODT table.</summary>
    public int MaxTableColumns { get; set; } = 256;
    /// <summary>Maximum cells allocated across all ODT tables, including repeated nested tables.</summary>
    public long MaxTableCells { get; set; } = 100_000;
    /// <summary>Maximum decoded table text characters after expanding repeated rows and cells, including nested tables.</summary>
    public long MaxTableTextCharacters { get; set; } = 16_000_000;
    /// <summary>Maximum nesting depth of ODT tables.</summary>
    public int MaxTableDepth { get; set; } = 32;

    /// <summary>Creates an independent copy of these settings.</summary>
    public WordOpenDocumentConversionOptions Clone() => (WordOpenDocumentConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new WordOpenDocumentConversionOptions {
            IncludeImages = IncludeImages,
            MaxTotalImageBytes = MaxTotalImageBytes,
            IncludeHeadersAndFooters = IncludeHeadersAndFooters,
            MaxTableRows = MaxTableRows,
            MaxTableColumns = MaxTableColumns,
            MaxTableCells = MaxTableCells,
            MaxTableTextCharacters = MaxTableTextCharacters,
            MaxTableDepth = MaxTableDepth
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Word and OpenDocument");
        if (Progress != null) throw new ArgumentException("Word and OpenDocument conversion reports no progress, so Progress must stay null.", nameof(Progress));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalImageBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableRows, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableColumns, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableCells, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableTextCharacters, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableDepth, 1);
    }

    internal static WordOpenDocumentConversionOptions CreateEffective(WordOpenDocumentConversionOptions? options) {
        WordOpenDocumentConversionOptions effective = options?.Clone() ?? new WordOpenDocumentConversionOptions();
        effective.Validate();
        return effective;
    }
}
