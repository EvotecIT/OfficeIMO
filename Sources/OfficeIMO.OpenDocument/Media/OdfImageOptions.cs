namespace OfficeIMO.OpenDocument;

/// <summary>Settings for an embedded ODP or ODG image frame.</summary>
[PowerForge.Fluent.Fluent]
public class OdfImageOptions {
    /// <summary>File name used only to check the declared extension against the detected format. The format is always detected from the content.</summary>
    /// <remarks>The path overloads use the source file name when this is null.</remarks>
    public string? FileName { get; set; }

    /// <summary>Frame name; null generates a unique name.</summary>
    public string? Name { get; set; }
}

/// <summary>Settings for an embedded ODT image frame.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdtImageOptions : OdfImageOptions {
    /// <summary>How the frame is anchored. The default keeps it inline with the text.</summary>
    public OdtImageAnchor Anchor { get; set; } = OdtImageAnchor.Inline;
}
