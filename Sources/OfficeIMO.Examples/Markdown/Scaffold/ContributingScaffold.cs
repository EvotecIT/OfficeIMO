using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Markdown;

/// <summary>
/// Scaffolds a CONTRIBUTING.md skeleton.
/// </summary>
internal static class MarkdownContributingScaffold {
    /// <summary>Builds a basic CONTRIBUTING document.</summary>
    /// <param name="projectName">Optional project name used in the intro sentence.</param>
    public static MarkdownDocument Contributing(string? projectName = null) {
        var name = string.IsNullOrWhiteSpace(projectName) ? "this project" : projectName;
        var md = MarkdownDocument.Create();
        md.AddHeading("Contributing", 1);
        md.AddParagraph($"Thanks for considering contributing to {name}!");
        md.AddHeading("How to contribute", 2);
        md.AddNumberedList(ol => ol
                .Item("Fork the repository")
                .Item("Create a feature branch")
                .Item("Make your changes with tests")
                .Item("Open a pull request"));
        md.AddHeading("Development setup", 2);
        md.AddCode("bash", "dotnet build\ndotnet test");
        md.AddHeading("Code of Conduct", 2);
        md.AddParagraph("By participating, you are expected to uphold our Code of Conduct.");
        return md;
    }
}
