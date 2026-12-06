namespace OfficeIMO.Markdown;

/// <summary>
/// Scaffolds a CONTRIBUTING.md skeleton.
/// </summary>
public static class MarkdownContributingScaffold {
    /// <summary>Builds a basic CONTRIBUTING document.</summary>
    /// <param name="projectName">Optional project name used in the intro sentence.</param>
    public static MarkdownDocument Contributing(string? projectName = null) {
        var name = string.IsNullOrWhiteSpace(projectName) ? "this project" : projectName;
        var md = MarkdownDocument.Create()
            .H1("Contributing")
            .Paragraph($"Thanks for considering contributing to {name}!")
            .H2("How to contribute")
            .NumberedList(ol => ol
                .Item("Fork the repository")
                .Item("Create a feature branch")
                .Item("Make your changes with tests")
                .Item("Open a pull request"))
            .H2("Development setup")
            .Code("bash", "dotnet build\ndotnet test")
            .H2("Code of Conduct")
            .Paragraph("By participating, you are expected to uphold our Code of Conduct.");
        return md;
    }
}
