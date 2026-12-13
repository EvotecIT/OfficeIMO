namespace OfficeIMO.Markdown;

/// <summary>
/// Controls whether Prism assets are written to the HTML or only listed for a host that merges them itself.
/// </summary>
public enum MarkdownAssetOutputMode {
    /// <summary>Write the link, style and script tags, and list the assets in <see cref="MarkdownHtmlParts.Assets"/>.</summary>
    Include = 0,
    /// <summary>Write no tags; only list the assets in <see cref="MarkdownHtmlParts.Assets"/>.</summary>
    ManifestOnly = 1
}
