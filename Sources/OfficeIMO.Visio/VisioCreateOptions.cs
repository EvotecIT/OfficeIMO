namespace OfficeIMO.Visio;

/// <summary>Controls how a new Visio document is created.</summary>
[PowerForge.Fluent.Fluent]
public sealed class VisioCreateOptions {
    /// <summary>
    /// Gets or sets the package family of the new document, or null for the family the destination path's extension names
    /// (a drawing when there is no path or the extension names none).
    /// </summary>
    public VisioPackageType? PackageType { get; set; }
}
