using OfficeIMO.Html;

namespace OfficeIMO.OneNote.Html;

/// <summary>Controls ordinary HTML import into typed offline OneNote models.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class HtmlOneNoteExportOptions : OfficeOutputOptions {
    private HtmlImportLimits _limits = new HtmlImportLimits();

    /// <summary>Shared native-artifact limits for this import operation.</summary>
    public HtmlImportLimits Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Name assigned to the generated section.</summary>
    public string SectionName { get; set; } = "Imported";

    /// <summary>Name assigned to the generated notebook.</summary>
    public string NotebookName { get; set; } = "Imported";

    /// <summary>Whether bounded data URI images are restored as native OneNote images.</summary>
    public bool IncludeImages { get; set; } = true;

    /// <summary>Creates an independent copy of these settings.</summary>
    public HtmlOneNoteExportOptions Clone() => (HtmlOneNoteExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new HtmlOneNoteExportOptions {
            Limits = _limits.Clone(),
            SectionName = SectionName,
            NotebookName = NotebookName,
            IncludeImages = IncludeImages
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("OneNote");
        if (Progress != null) throw new ArgumentException("HTML to OneNote reports no progress, so Progress must stay null.", nameof(Progress));
        _limits.Validate();
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static HtmlOneNoteExportOptions CreateEffective(HtmlOneNoteExportOptions? options) {
        HtmlOneNoteExportOptions effective = options?.Clone() ?? new HtmlOneNoteExportOptions();
        effective.Validate();
        return effective;
    }
}
