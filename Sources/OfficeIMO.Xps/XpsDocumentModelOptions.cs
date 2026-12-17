namespace OfficeIMO.Xps;

/// <summary>Options for projecting an XPS document into the shared document model.</summary>
[PowerForge.Fluent.Fluent]
public sealed class XpsDocumentModelOptions {
    /// <summary>Optional source path or logical name recorded on the model.</summary>
    public string? SourceName { get; set; }

    /// <summary>Includes self-contained page SVG assets through the strict native renderer.</summary>
    public bool IncludeSvgPreviewAssets { get; set; }
}
