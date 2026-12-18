namespace OfficeIMO.Adf;

/// <summary>Options for <see cref="AdfDocument.Create(AdfCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class AdfCreateOptions {
    /// <summary>The ADF schema version the document declares. Defaults to 1, the current version.</summary>
    public int Version { get; set; } = 1;
}
