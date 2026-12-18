namespace OfficeIMO.OpenDocument;

/// <summary>
/// Options for creating an OpenDocument text, spreadsheet, presentation or drawing with
/// <see cref="OdtDocument.Create(OdfCreateOptions?)"/>, <see cref="OdsDocument.Create(OdfCreateOptions?)"/>,
/// <see cref="OdpDocument.Create(OdfCreateOptions?)"/> or <see cref="OdgDocument.Create(OdfCreateOptions?)"/>.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OdfCreateOptions {
    /// <summary>The OpenDocument version the new package declares and is written in. Defaults to <see cref="OdfVersion.V1_4"/>.</summary>
    public OdfVersion Version { get; set; } = OdfVersion.V1_4;
}
