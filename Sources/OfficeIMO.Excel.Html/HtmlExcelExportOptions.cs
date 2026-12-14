using OfficeIMO.Html;

namespace OfficeIMO.Excel.Html;

/// <summary>
/// Options for importing semantic OfficeIMO Excel HTML into a workbook.
/// </summary>
/// <remarks>
/// HTML to Excel reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null, and formats no culture-dependent values,
/// so <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class HtmlExcelExportOptions : OfficeOutputOptions {
    private HtmlImportLimits _limits = new HtmlImportLimits();

    /// <summary>Shared native-artifact limits for this import operation.</summary>
    public HtmlImportLimits Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Controls semantic restoration versus ordinary HTML table import.</summary>
    public HtmlImportMode Mode { get; set; } = HtmlImportMode.Semantic;

    /// <summary>
    /// Imports explicitly annotated text, number, Boolean, and date/time values from ordinary HTML table cells.
    /// Applies to generic imports, including the generic path selected by <see cref="HtmlImportMode.Auto"/>.
    /// Unannotated cells remain text and generic formula metadata is never executed.
    /// Date/time metadata must contain a complete ISO calendar date, optionally followed by a time with minutes,
    /// seconds, and up to seven fractional second digits. Explicit Z or +/-HH:mm zones normalize to UTC;
    /// unzoned values retain their wall-clock time. Invalid metadata falls back to visible text with a diagnostic.
    /// </summary>
    public bool ImportTypedCellValues { get; set; }

    /// <summary>
    /// Imports images embedded as data URIs from the semantic image inventory.
    /// </summary>
    public bool IncludeImages { get; set; } = true;

    /// <summary>
    /// Imports chart inventory items as native charts when the worksheet table contains enough data.
    /// </summary>
    public bool ImportChartInventory { get; set; } = true;

    /// <summary>
    /// Imports comment inventory items as native cell comments.
    /// </summary>
    public bool ImportComments { get; set; } = true;

    /// <summary>
    /// Imports formula inventory items as native cell formulas.
    /// </summary>
    public bool ImportFormulas { get; set; } = true;

    /// <summary>
    /// Imports formulas from untrusted semantic HTML as well, when <see cref="ImportFormulas"/> is on.
    /// Keep it off unless the formulas come from a source you checked.
    /// </summary>
    public bool ImportUntrustedFormulas { get; set; }

    /// <summary>Maps bounded positioned, floating, flex, and grid regions to editable cells and drawing anchors.</summary>
    public bool ImportEditableLayoutRegions { get; set; } = true;

    /// <summary>Creates an independent copy.</summary>
    public HtmlExcelExportOptions Clone() => (HtmlExcelExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new HtmlExcelExportOptions {
            Limits = Limits.Clone(),
            Mode = Mode,
            ImportTypedCellValues = ImportTypedCellValues,
            IncludeImages = IncludeImages,
            ImportChartInventory = ImportChartInventory,
            ImportComments = ImportComments,
            ImportFormulas = ImportFormulas,
            ImportUntrustedFormulas = ImportUntrustedFormulas,
            ImportEditableLayoutRegions = ImportEditableLayoutRegions
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("HTML to Excel");
        if (Progress != null) throw new ArgumentException("HTML to Excel reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(HtmlImportMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
        Limits.Validate();
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static HtmlExcelExportOptions CreateEffective(HtmlExcelExportOptions? options) {
        HtmlExcelExportOptions effective = options?.Clone() ?? new HtmlExcelExportOptions();
        effective.Validate();
        return effective;
    }
}
