using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Controls projection of a Visio document into the neutral OfficeIMO document model.</summary>
[PowerForge.Fluent.Fluent]
public sealed class VisioDocumentProjectionOptions {
    /// <summary>Maximum shape-data rows retained per page. The default is 200 rows.</summary>
    public int MaxTableRows { get; set; } = 200;

    /// <summary>When true, includes an SVG preview asset for every projected page.</summary>
    public bool IncludeSvgPreviewAssets { get; set; }

    /// <summary>When true, includes a PNG preview asset for every projected page.</summary>
    public bool IncludePngPreviewAssets { get; set; }

    private VisioImageExportOptions _previewImageOptions = new VisioImageExportOptions();

    /// <summary>
    /// Rendering settings for the preview assets. Each asset sets its own <see cref="OfficeImageExportOptions.Format"/>
    /// and renders one page, so <see cref="OfficeImageExportOptions.PageSelector"/> must stay null.
    /// </summary>
    public VisioImageExportOptions PreviewImageOptions {
        get => _previewImageOptions;
        set => _previewImageOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    internal VisioDocumentProjectionOptions Snapshot() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTableRows);
        return Clone();
    }

    // An unvalidated copy for options types that hold these settings.
    internal VisioDocumentProjectionOptions Clone() {
        return new VisioDocumentProjectionOptions {
            MaxTableRows = MaxTableRows,
            IncludeSvgPreviewAssets = IncludeSvgPreviewAssets,
            IncludePngPreviewAssets = IncludePngPreviewAssets,
            PreviewImageOptions = PreviewImageOptions.Clone()
        };
    }
}
