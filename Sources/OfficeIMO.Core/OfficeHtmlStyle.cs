using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>Built-in stylesheet presets for HTML output. The colors and fonts come separately from an <see cref="OfficeTheme"/>.</summary>
public enum OfficeHtmlStyle {
    /// <summary>No opinionated document styling beyond each renderer's defaults.</summary>
    Plain,

    /// <summary>Neutral document styling that resembles a clean Word document.</summary>
    WordLike,

    /// <summary>Polished technical-document styling for guides, READMEs, and specifications.</summary>
    TechnicalDocument,

    /// <summary>GitHub-inspired styling for README-like documents. Markdown HTML follows the reader's light or dark preference.</summary>
    GitHubLike,

    /// <summary>Compact styling for dense notes and technical references.</summary>
    Compact,

    /// <summary>Report-oriented styling with stronger tables and section hierarchy.</summary>
    Report,

    /// <summary>Lightweight readable defaults.</summary>
    Clean,

    /// <summary>GitHub-inspired styling, always light.</summary>
    GitHubLight,

    /// <summary>GitHub-inspired styling, always dark.</summary>
    GitHubDark,

    /// <summary>Compact styling for embedding in chat interfaces, always light.</summary>
    ChatLight,

    /// <summary>Compact styling for embedding in chat interfaces, always dark.</summary>
    ChatDark,

    /// <summary>Compact styling for embedding in chat interfaces that follows the reader's light or dark preference.</summary>
    ChatAuto
}
