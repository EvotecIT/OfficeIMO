using OfficeIMO.Visio;

namespace OfficeIMO.Reader.Visio;

/// <summary>
/// Options for Visio ingestion registered through <see cref="OfficeDocumentReaderBuilderVisioExtensions"/>.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderVisioOptions {
    /// <summary>
    /// When true, emits per-page SVG preview asset metadata in read results.
    /// </summary>
    public bool IncludeSvgPreviewAssets { get; set; }

    /// <summary>
    /// When true, emits per-page PNG preview asset metadata in read results.
    /// </summary>
    public bool IncludePngPreviewAssets { get; set; }

    private VisioImageExportOptions _previewImageOptions = new VisioImageExportOptions();

    /// <summary>
    /// Rendering settings for the SVG and PNG preview assets. Each asset sets its own format and renders one page.
    /// </summary>
    public VisioImageExportOptions PreviewImageOptions {
        get => _previewImageOptions;
        set => _previewImageOptions = value ?? throw new ArgumentNullException(nameof(value));
    }
}
