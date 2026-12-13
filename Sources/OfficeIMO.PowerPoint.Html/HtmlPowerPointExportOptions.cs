using OfficeIMO.Html;

namespace OfficeIMO.PowerPoint.Html;

/// <summary>
/// Options for importing semantic OfficeIMO PowerPoint HTML into a presentation.
/// </summary>
/// <remarks>
/// HTML to PowerPoint reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null, and formats no culture-dependent values,
/// so <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class HtmlPowerPointExportOptions : OfficeOutputOptions {
    private HtmlImportLimits _limits = new HtmlImportLimits();
    private HtmlUrlPolicy _hyperlinkUrlPolicy = HtmlUrlPolicy.CreateHyperlinkProfile();

    /// <summary>Shared native-artifact limits for this import operation.</summary>
    public HtmlImportLimits Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Controls semantic restoration versus ordinary HTML section import.</summary>
    public HtmlImportMode Mode { get; set; } = HtmlImportMode.Semantic;

    /// <summary>
    /// Imports semantic slide tables as native PowerPoint tables.
    /// </summary>
    public bool ImportTables { get; set; } = true;

    /// <summary>
    /// Imports pictures embedded as data URIs from the semantic picture inventory.
    /// </summary>
    public bool IncludeImages { get; set; } = true;

    /// <summary>
    /// Imports chart inventory items as native charts with reconstructed placeholder data.
    /// </summary>
    public bool ImportChartInventory { get; set; } = true;

    /// <summary>
    /// Imports presenter notes when they are present in the semantic extraction proof.
    /// </summary>
    public bool ImportNotes { get; set; } = true;

    /// <summary>Maps bounded positioned, floating, flex, and grid regions to editable slide geometry.</summary>
    public bool ImportEditableLayoutRegions { get; set; } = true;

    /// <summary>Policy applied to imported hyperlinks, including target-specific run metadata.</summary>
    public HtmlUrlPolicy HyperlinkUrlPolicy {
        get => _hyperlinkUrlPolicy;
        set => _hyperlinkUrlPolicy = value ?? throw new ArgumentNullException(nameof(value));
    }

    // Ordinary href values have already passed the document policy during HTML
    // normalization. Target-specific metadata still uses the complete policy.
    internal HtmlUrlPolicy? NormalizedHyperlinkUrlPolicy { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public HtmlPowerPointExportOptions Clone() => (HtmlPowerPointExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new HtmlPowerPointExportOptions {
            Limits = Limits.Clone(),
            Mode = Mode,
            ImportTables = ImportTables,
            IncludeImages = IncludeImages,
            ImportChartInventory = ImportChartInventory,
            ImportNotes = ImportNotes,
            ImportEditableLayoutRegions = ImportEditableLayoutRegions,
            HyperlinkUrlPolicy = HyperlinkUrlPolicy.Clone(),
            NormalizedHyperlinkUrlPolicy = NormalizedHyperlinkUrlPolicy?.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("HTML to PowerPoint");
        if (Progress != null) throw new ArgumentException("HTML to PowerPoint reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(HtmlImportMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
        Limits.Validate();
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static HtmlPowerPointExportOptions CreateEffective(HtmlPowerPointExportOptions? options) {
        HtmlPowerPointExportOptions effective = options?.Clone() ?? new HtmlPowerPointExportOptions();
        effective.Validate();
        return effective;
    }
}
