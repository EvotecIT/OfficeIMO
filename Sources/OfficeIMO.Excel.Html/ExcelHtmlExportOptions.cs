using OfficeIMO.Html;

namespace OfficeIMO.Excel.Html;

/// <summary>
/// Options for exporting Excel workbooks and worksheets to HTML.
/// </summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.Culture"/> formats the visible cell values and chart labels; null keeps them invariant, and
/// the <c>data-officeimo</c> attributes that carry typed values are invariant either way. A visual review without a culture here
/// uses the one on <see cref="VisualOptions"/>. Excel to HTML reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ExcelHtmlExportOptions : OfficeOutputOptions {
    private OfficeHtmlDocumentOptions _documentOutput = new() { Language = "en", BodyClass = "officeimo-excel-html" };
    private ExcelImageExportOptions _visualOptions = new() {
        Content = ExcelImageExportContent.Default | ExcelImageExportContent.CommentBodies
    };

    /// <summary>Default maximum worksheet rows projected to semantic HTML.</summary>
    public static int DefaultMaxRowsPerSheet => 10000;

    /// <summary>Default maximum worksheet columns projected to semantic HTML.</summary>
    public static int DefaultMaxColumnsPerSheet => 1024;

    /// <summary>Default maximum worksheet cells visited while projecting semantic HTML.</summary>
    public static int DefaultMaxCellsPerSheet => 1000000;

    /// <summary>Default maximum merged-range records inspected per worksheet.</summary>
    public static int DefaultMaxMergedRangesPerSheet => 10000;

    /// <summary>What to write: worksheet tables, the default, or a positioned visual review of the sheets.</summary>
    public ExcelHtmlExportProfile ExportProfile { get; set; }

    /// <summary>The HTML document around the content: shell, title, language, stylesheet delivery, body class and line ending.</summary>
    public OfficeHtmlDocumentOptions DocumentOutput {
        get => _documentOutput;
        set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Built-in stylesheet written when <see cref="OfficeHtmlDocumentOptions.DefaultStyles"/> is on.</summary>
    public OfficeHtmlStyle Style { get; set; } = OfficeHtmlStyle.WordLike;

    /// <summary>Colors and fonts that replace the ones of <see cref="Style"/>. Null keeps the stylesheet's own.</summary>
    public OfficeTheme? Theme { get; set; }

    /// <summary>
    /// Whether the output starts with an <c>h1</c> showing the title. The document title is written either way.
    /// </summary>
    public OfficeHeadingMode Heading { get; set; }

    /// <summary>
    /// Whether each sheet starts with an <c>h2</c> showing its name. When omitted, the sheet's section carries the name as its
    /// accessible label instead.
    /// </summary>
    public OfficeHeadingMode SheetHeadings { get; set; }

    /// <summary>Maximum number of used-range rows exported per worksheet. Null uses the bounded default.</summary>
    public int? MaxRowsPerSheet { get; set; } = DefaultMaxRowsPerSheet;

    /// <summary>Maximum number of used-range columns exported per worksheet. Null uses the bounded default.</summary>
    public int? MaxColumnsPerSheet { get; set; } = DefaultMaxColumnsPerSheet;

    /// <summary>Maximum number of worksheet cells visited per semantic HTML table.</summary>
    public int MaxCellsPerSheet { get; set; } = DefaultMaxCellsPerSheet;

    /// <summary>Maximum number of merged-range records inspected per semantic HTML table.</summary>
    public int MaxMergedRangesPerSheet { get; set; } = DefaultMaxMergedRangesPerSheet;

    /// <summary>Text used for empty cells.</summary>
    public string EmptyCellText { get; set; } = string.Empty;

    /// <summary>
    /// Whether the first worksheet row is written as table headers. Defaults to <see cref="ExcelHtmlHeaderMode.FirstRow"/>.
    /// </summary>
    public ExcelHtmlHeaderMode HeaderMode { get; set; } = ExcelHtmlHeaderMode.FirstRow;

    /// <summary>
    /// How the visual review draws the sheets. The default draws comment bodies next to their cells. The review is always SVG, so
    /// the image format is ignored.
    /// </summary>
    public ExcelImageExportOptions VisualOptions {
        get => _visualOptions;
        set => _visualOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Includes a deterministic semantic inventory for pivot tables. Interactive pivot behavior,
    /// caches, slicers, and timelines remain native workbook features and are not executed in HTML.
    /// </summary>
    public bool IncludePivotInventory { get; set; } = true;

    /// <summary>
    /// Writes worksheet presentation to semantic tables: cell fills, table-style header fills,
    /// conditional fills and data bars, number formats and spreadsheet alignment. Defaults to true.
    /// When false, cells keep their raw text and only font styling is emitted.
    /// </summary>
    public bool IncludeCellPresentation { get; set; } = true;

    /// <summary>Writes worksheet charts as inline SVG in semantic tables, with the chart data in a collapsible table. Defaults to true.</summary>
    public bool IncludeCharts { get; set; } = true;

    /// <summary>Appends a formula inventory (formula text, cached values and dependencies) after each worksheet. Defaults to false.</summary>
    public bool IncludeFormulaInventory { get; set; }

    /// <summary>Shows object metadata such as chart type, series counts, anchor cells and pixel sizes as visible text. Defaults to false; the data attributes are always written.</summary>
    public bool IncludeObjectMetadata { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public ExcelHtmlExportOptions Clone() => (ExcelHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ExcelHtmlExportOptions {
            ExportProfile = ExportProfile,
            DocumentOutput = DocumentOutput.Clone(),
            Style = Style,
            Theme = Theme,
            Heading = Heading,
            SheetHeadings = SheetHeadings,
            MaxRowsPerSheet = MaxRowsPerSheet,
            MaxColumnsPerSheet = MaxColumnsPerSheet,
            MaxCellsPerSheet = MaxCellsPerSheet,
            MaxMergedRangesPerSheet = MaxMergedRangesPerSheet,
            EmptyCellText = EmptyCellText,
            HeaderMode = HeaderMode,
            VisualOptions = VisualOptions.Clone(),
            IncludePivotInventory = IncludePivotInventory,
            IncludeCellPresentation = IncludeCellPresentation,
            IncludeCharts = IncludeCharts,
            IncludeFormulaInventory = IncludeFormulaInventory,
            IncludeObjectMetadata = IncludeObjectMetadata
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Excel to HTML reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(ExcelHtmlExportProfile), ExportProfile)) throw new ArgumentOutOfRangeException(nameof(ExportProfile));
        if (!Enum.IsDefined(typeof(ExcelHtmlHeaderMode), HeaderMode)) throw new ArgumentOutOfRangeException(nameof(HeaderMode));
        if (!Enum.IsDefined(typeof(OfficeHtmlStyle), Style)) throw new ArgumentOutOfRangeException(nameof(Style));
        if (!Enum.IsDefined(typeof(OfficeHeadingMode), Heading)) throw new ArgumentOutOfRangeException(nameof(Heading));
        if (!Enum.IsDefined(typeof(OfficeHeadingMode), SheetHeadings)) throw new ArgumentOutOfRangeException(nameof(SheetHeadings));
        if (MaxRowsPerSheet < 1) throw new ArgumentOutOfRangeException(nameof(MaxRowsPerSheet), "The worksheet row limit must be positive.");
        if (MaxColumnsPerSheet < 1) throw new ArgumentOutOfRangeException(nameof(MaxColumnsPerSheet), "The worksheet column limit must be positive.");
        if (MaxCellsPerSheet < 1) throw new ArgumentOutOfRangeException(nameof(MaxCellsPerSheet), "The worksheet cell limit must be positive.");
        if (MaxMergedRangesPerSheet < 1) throw new ArgumentOutOfRangeException(nameof(MaxMergedRangesPerSheet), "The merged range limit must be positive.");
        DocumentOutput.Validate();
        VisualOptions.Validate();
    }

    /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
    internal static ExcelHtmlExportOptions CreateEffective(ExcelHtmlExportOptions? options, string? path = null) {
        ExcelHtmlExportOptions effective = options?.Clone() ?? new ExcelHtmlExportOptions();
        effective.Validate();
        OfficeHtmlStylesheetFile.Bind(effective.DocumentOutput, path, effective.FileConflict);
        return effective;
    }
}
