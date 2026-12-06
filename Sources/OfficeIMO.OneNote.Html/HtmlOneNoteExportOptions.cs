using OfficeIMO.Html;

namespace OfficeIMO.OneNote.Html;

/// <summary>Controls ordinary HTML import into typed offline OneNote models.</summary>
[PowerForge.Fluent.Fluent]
public sealed class HtmlOneNoteExportOptions {
    private HtmlImportLimits _limits = new HtmlImportLimits();

    /// <summary>Shared native-artifact limits for this import operation.</summary>
    public HtmlImportLimits Limits {
        get => _limits;
        set => _limits = value ?? new HtmlImportLimits();
    }

    /// <summary>Name assigned to the generated section.</summary>
    public string SectionName { get; set; } = "Imported";

    /// <summary>Name assigned to the generated notebook.</summary>
    public string NotebookName { get; set; } = "Imported";

    /// <summary>Whether bounded data URI images are restored as native OneNote images.</summary>
    public bool ImportImages { get; set; } = true;

    /// <summary>Throws <see cref="OfficeConversionException"/> when the conversion reports loss.</summary>
    public bool FailOnLoss { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public HtmlOneNoteExportOptions Clone() => new HtmlOneNoteExportOptions {
        Limits = Limits.Clone(),
        SectionName = SectionName,
        NotebookName = NotebookName,
        ImportImages = ImportImages,
        FailOnLoss = FailOnLoss
    };
}
