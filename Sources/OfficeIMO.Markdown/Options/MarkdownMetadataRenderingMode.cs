namespace OfficeIMO.Markdown;

/// <summary>Controls whether the Markdown writer includes front matter or abbreviation definitions.</summary>
public enum MarkdownMetadataRenderingMode {
    /// <summary>Include the selected metadata in Markdown output.</summary>
    Preserve,

    /// <summary>Leave the selected metadata out of Markdown output.</summary>
    Omit
}
