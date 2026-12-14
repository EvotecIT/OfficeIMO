namespace OfficeIMO.Markdown.Html;

/// <summary>
/// Controls how HTML-to-Markdown conversion handles elements that do not map to a built-in Markdown construct.
/// </summary>
public enum MarkdownHtmlUnknownTagHandling {
    /// <summary>Preserve the original HTML of the unsupported element.</summary>
    Preserve = 0,

    /// <summary>Drop the unsupported element and its children.</summary>
    Drop = 1,

    /// <summary>Ignore the unsupported element wrapper and convert its children.</summary>
    Bypass = 2,

    /// <summary>Fail conversion when an unsupported element is encountered.</summary>
    Raise = 3
}
