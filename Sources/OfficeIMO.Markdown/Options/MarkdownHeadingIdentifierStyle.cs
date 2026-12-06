namespace OfficeIMO.Markdown;

/// <summary>
/// Controls how automatic heading identifier slugs are generated during HTML rendering.
/// </summary>
public enum MarkdownHeadingIdentifierStyle {
    /// <summary>
    /// OfficeIMO's historical ASCII-oriented slug behavior.
    /// </summary>
    OfficeIMO,

    /// <summary>
    /// Lowercase ASCII letters and digits plus <c>_</c>, <c>.</c> and <c>-</c>; a heading with no
    /// ASCII identifier text gets <c>section</c>.
    /// </summary>
    AsciiWithSectionFallback,

    /// <summary>
    /// GitHub-style identifiers that preserve Unicode letters and digits where possible.
    /// </summary>
    GitHub
}
