namespace OfficeIMO;

/// <summary>How an export to a text format delivers the images of the source document.</summary>
/// <remarks>Each exporter documents the values it supports and rejects the others.</remarks>
public enum OfficeImageExportMode {
    /// <summary>Writes image files beside a path save when the exporter can link them, and embeds images everywhere else.</summary>
    Auto = 0,

    /// <summary>Embeds image data in the output.</summary>
    Embedded = 1,

    /// <summary>Writes image files and links them from the output.</summary>
    Files = 2,

    /// <summary>Writes a readable placeholder in place of the image.</summary>
    Placeholder = 3,

    /// <summary>Leaves images out of the output.</summary>
    None = 4
}
