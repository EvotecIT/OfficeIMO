namespace OfficeIMO.Pdf;

/// <summary>
/// Configures optional behavior for first-party PDF merge operations.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfMergeOptions {
    /// <summary>
    /// Gets or sets the catalog-structure policy used by the merge. The default preserves the
    /// historical behavior where the first source owns document-level structures.
    /// </summary>
    public PdfMergePolicy Policy { get; set; } = new PdfMergePolicy();

    /// <summary>
    /// Gets or sets whether supported visual annotations should be painted into page content before pages are merged.
    /// Link annotations, form fields, and unsupported annotation shapes remain unchanged unless another OfficeIMO.Pdf operation handles them.
    /// </summary>
    public bool FlattenVisualAnnotations { get; set; }

    /// <summary>
    /// Gets or sets page resize options applied to each input PDF before pages are merged.
    /// Use this to normalize mixed source page sizes into a fixed output paper size.
    /// </summary>
    public PdfPageResizeOptions? ResizePages { get; set; }

    /// <summary>
    /// Receives the merge report: per-source inventory, the structure decisions and the output readback.
    /// </summary>
    public Action<PdfMergeReport>? OnReport { get; set; }
}
