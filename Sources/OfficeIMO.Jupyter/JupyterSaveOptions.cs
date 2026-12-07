namespace OfficeIMO.Jupyter;

/// <summary>Controls how a notebook is serialized as nbformat 4.</summary>
[PowerForge.Fluent.Fluent]
public sealed class JupyterSaveOptions {
    /// <summary>Gets or sets whether JSON is indented for review. The default is true.</summary>
    public bool Indented { get; set; } = true;

    /// <summary>Gets or sets whether to allow reported normalization losses, including version 3 worksheet flattening.</summary>
    public bool AllowLoss { get; set; }

    /// <summary>Allows preserved source fields with reported structural defects. Authored fields are still validated.</summary>
    public bool PreserveMalformedSource { get; set; }
}
