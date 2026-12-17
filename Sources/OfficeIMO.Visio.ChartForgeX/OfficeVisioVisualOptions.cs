using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

/// <summary>Configures native editable Visio projection of a ChartForgeX visual artifact.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> set to <see cref="OfficeLossPolicy.Fail"/> throws <see cref="OfficeConversionException"/>,
/// carrying the report, when the projection approximates or leaves out part of the source. The projection builds a document in
/// memory and writes no file, so <see cref="OfficeOutputOptions.FileConflict"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// do not apply and <see cref="OfficeOutputOptions.Culture"/> must stay null. The conversion returns its report in the result, so
/// <see cref="OfficeOutputOptions.OnReport"/> is not called.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeVisioVisualOptions : OfficeOutputOptions {
    /// <summary>Overrides graph styling. When null, card, border, and text colors follow the source theme with portable Arial text.</summary>
    public OfficeIMO.Visio.VisioStyleTheme? NativeTheme { get; set; }

    /// <summary>Gets or sets the ChartForgeX render options used when a typed artifact is converted to its semantic envelope. Null uses the ChartForgeX defaults.</summary>
    public VisualArtifactRenderOptions? RenderOptions { get; set; }

    /// <summary>Chooses prepared geometry or native reflow. Auto preserves complete topology bounds.</summary>
    public OfficeVisioVisualLayoutMode LayoutMode { get; set; } = OfficeVisioVisualLayoutMode.Auto;

    /// <summary>Gets or sets the Visio page name.</summary>
    public string PageName { get; set; } = "Visual Artifact";

    /// <summary>Gets or sets whether a non-empty artifact title is added as an editable Visio title.</summary>
    public bool IncludeTitle { get; set; } = true;

    /// <summary>Gets or sets whether topology and flow groups become editable Visio containers.</summary>
    public bool IncludeGroups { get; set; } = true;

    /// <summary>Groups prepared topology shapes under their native Visio group shapes. Applies when groups are included and layout is preserved.</summary>
    public bool UseNativeShapeGroups { get; set; }

    /// <summary>Gets or sets whether product-neutral metadata and details are written as Visio Shape Data.</summary>
    public bool IncludeShapeData { get; set; } = true;

    /// <summary>Gets or sets whether safe CFX hyperlinks are attached to native Visio shapes and connectors.</summary>
    public bool IncludeHyperlinks { get; set; } = true;

    /// <summary>Gets or sets whether the CFX natural pixel size is used as the minimum Visio page size.</summary>
    /// <remarks>The default is false so native Visio builders size the page to their editable content.</remarks>
    public bool UseNaturalPageSize { get; set; }

    /// <summary>Gets or sets the pixels per inch used for preserved geometry and natural page sizing. Defaults to 96.</summary>
    public double Dpi { get; set; } = 96D;

    /// <summary>Creates an independent copy. <see cref="NativeTheme"/> and <see cref="RenderOptions"/> are shared, not copied.</summary>
    public OfficeVisioVisualOptions Clone() => (OfficeVisioVisualOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var clone = (OfficeVisioVisualOptions)MemberwiseClone();
        CopyOutputOptionsTo(clone);
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Visio visual");
        if (!Enum.IsDefined(typeof(OfficeVisioVisualLayoutMode), LayoutMode))
            throw new ArgumentOutOfRangeException(nameof(LayoutMode), LayoutMode, "Unknown layout mode.");
        if (string.IsNullOrWhiteSpace(PageName))
            throw new ArgumentException("Page name cannot be null or whitespace.", nameof(PageName));
        if (Dpi <= 0D || double.IsNaN(Dpi) || double.IsInfinity(Dpi))
            throw new ArgumentOutOfRangeException(nameof(Dpi), Dpi, "Dpi must be positive and finite.");
    }

    /// <summary>The validated copy one conversion works on.</summary>
    internal static OfficeVisioVisualOptions Snapshot(OfficeVisioVisualOptions? options) {
        OfficeVisioVisualOptions snapshot = options?.Clone() ?? new OfficeVisioVisualOptions();
        snapshot.Validate();
        return snapshot;
    }

    internal OfficeVisioVisualOptions ForPage(string name) {
        var copy = Clone();
        copy.PageName = name;
        return copy;
    }
}

/// <summary>Controls native diagram layout during conversion.</summary>
public enum OfficeVisioVisualLayoutMode {
    /// <summary>Preserve complete topology bounds; otherwise use native reflow.</summary>
    Auto,
    /// <summary>Require topology bounds and preserve their geometry. Missing bounds fail closed.</summary>
    Preserve,
    /// <summary>Use the native Visio layout and report normalization.</summary>
    Reflow
}
