using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Markdown;

/// <summary>
/// Scaffolds a simple Keep a Changelog-compliant CHANGELOG.md skeleton.
/// </summary>
internal static class MarkdownChangelogScaffold {
    /// <summary>Builds a basic CHANGELOG document.</summary>
    /// <param name="projectName">Optional project name for the header.</param>
    public static MarkdownDocument Changelog(string? projectName = null) {
        var title = string.IsNullOrWhiteSpace(projectName) ? "Changelog" : projectName + " Changelog";
        var md = MarkdownDocument.Create();
        md.AddHeading(title, 1);
        md.AddParagraph("All notable changes to this project will be documented in this file.");
        md.AddParagraph("The format is based on Keep a Changelog and this project adheres to Semantic Versioning.");
        md.AddHeading("Unreleased", 2);
        md.AddList(ul => ul.Item("Added").Item("Changed").Item("Fixed"));
        return md;
    }
}
