namespace OfficeIMO.Markdown;

/// <summary>Controls creation of a Markdown document.</summary>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownCreateOptions {
    /// <summary>Optional Markdown template copied into the new document.</summary>
    public string? Template { get; set; }
}
