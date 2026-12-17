namespace OfficeIMO.Markdown;

/// <summary>
/// Named Markdown dialects shared by readers and writers.
/// </summary>
public enum MarkdownProfile {
    /// <summary>OfficeIMO defaults including richer OfficeIMO markdown extensions.</summary>
    OfficeIMO,

    /// <summary>CommonMark-oriented syntax that avoids GitHub-only markdown syntax where practical.</summary>
    CommonMark,

    /// <summary>GitHub Flavored Markdown syntax for README and GitHub documentation workflows.</summary>
    GitHubFlavoredMarkdown,

    /// <summary>Portable OfficeIMO subset for stricter or parity-sensitive hosts.</summary>
    Portable
}
