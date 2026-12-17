using OfficeIMO.Word;

namespace OfficeIMO.Reader.Word;

/// <summary>Controls Word document projection into Reader chunks.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderWordOptions {
    /// <summary>Includes footnotes and endnotes in the Markdown projection.</summary>
    public bool IncludeFootnotes { get; set; } = true;

    /// <summary>
    /// When true, projects positioned text from the shared Word/PDF page layout into page blocks.
    /// The normalized block collection uses these rendered text lines; logical tables and links
    /// remain document-scoped. This is opt-in because pagination is more expensive than logical text extraction.
    /// </summary>
    public bool IncludePageLocations { get; set; }

    /// <summary>
    /// Optional font, resource, and rendering options used by shared Word pagination.
    /// LayoutOptions configures the same page layout used by PDF export.
    /// PageSelector is ignored because Reader always builds the complete page index.
    /// </summary>
    public WordImageExportOptions? PageLocationOptions { get; set; }

    /// <summary>
    /// Import options for the legacy word-processing handlers (including content-routed Word for DOS <c>.doc</c>).
    /// Used by <see cref="OfficeDocumentReaderBuilderWordExtensions.AddLegacyWordHandler"/> and
    /// <see cref="OfficeDocumentReaderBuilderWordExtensions.AddWordAndLegacyHandlers"/>.
    /// </summary>
    public global::OfficeIMO.Word.Legacy.WordProcessorImportOptions? LegacyImport { get; set; }
}
