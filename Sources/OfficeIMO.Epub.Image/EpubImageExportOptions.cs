using OfficeIMO.Html;

namespace OfficeIMO.Epub.Image;

/// <summary>HTML-backed EPUB chapter image-export options.</summary>
/// <remarks>
/// <see cref="OfficeIMO.OfficeImageExportOptions.PageSelector"/> picks chapters by their one-based position among the extracted chapters;
/// null exports every chapter. In paged mode every page of a selected chapter is exported.
/// <see cref="OfficeIMO.OfficeImageExportOptions.MaxDegreeOfParallelism"/> renders that many chapters at once.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EpubImageExportOptions : HtmlRenderOptions {
    /// <summary>Creates one continuous preview per chapter; paged output remains available through the shared mode setting.</summary>
    public EpubImageExportOptions() => Mode = HtmlRenderMode.Continuous;

    /// <summary>Adds a chapter heading when the raw chapter markup does not already expose one.</summary>
    public bool IncludeChapterHeadings { get; set; } = true;

    /// <summary>Maps EPUB package diagnostics into every exported result.</summary>
    public bool IncludePackageDiagnostics { get; set; } = true;

    /// <summary>Creates an independent copy of these settings, including nested options. Values are validated when an export uses them.</summary>
    public new EpubImageExportOptions Clone() => (EpubImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        EpubImageExportOptions clone = CopyTo(new EpubImageExportOptions());
        clone.IncludeChapterHeadings = IncludeChapterHeadings;
        clone.IncludePackageDiagnostics = IncludePackageDiagnostics;
        return clone;
    }
}
