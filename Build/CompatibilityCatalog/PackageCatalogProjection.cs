using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;

/// <summary>
/// Projects the published packages into <c>Docs/officeimo.package-catalog.md</c>: one row per package with the
/// description from its project file and a link to its README. <c>Build/project.build.json</c> decides what is published.
/// </summary>
internal static class PackageCatalogProjection {
    private const string StartMarker = "<!-- officeimo-packages:start -->";
    private const string EndMarker = "<!-- officeimo-packages:end -->";

    internal static string Create(string repositoryRoot, string catalogPath) {
        string content = File.ReadAllText(catalogPath).Replace("\r\n", "\n");
        int start = content.IndexOf(StartMarker, StringComparison.Ordinal);
        int end = content.IndexOf(EndMarker, StringComparison.Ordinal);
        if (start < 0 || end < start) {
            throw new InvalidDataException("The package catalog must contain one package list block.");
        }
        return content[..start] + Render(repositoryRoot) + content[end..];
    }

    private static string Render(string repositoryRoot) {
        using JsonDocument build = JsonDocument.Parse(
            File.ReadAllText(Path.Combine(repositoryRoot, "Build", "project.build.json")),
            new JsonDocumentOptions { CommentHandling = JsonCommentHandling.Skip, AllowTrailingCommas = true });
        string[] packages = build.RootElement.GetProperty("ExpectedVersionMap").EnumerateObject()
            .Select(static package => package.Name)
            .Order(StringComparer.OrdinalIgnoreCase)
            .ToArray();

        var output = new StringBuilder(StartMarker).Append('\n')
            .Append("| Package | What it does |\n")
            .Append("| --- | --- |\n");
        foreach (string package in packages) {
            string directory = Path.Combine(repositoryRoot, "Sources", package);
            string? description = XDocument.Load(Path.Combine(directory, package + ".csproj"))
                .Descendants("Description").FirstOrDefault()?.Value;
            if (string.IsNullOrWhiteSpace(description)) {
                throw new InvalidDataException($"{package}.csproj needs a Description for the package catalog.");
            }
            if (!File.Exists(Path.Combine(directory, "README.md"))) {
                throw new InvalidDataException($"{package} needs a README.md for the package catalog.");
            }
            string text = Regex.Replace(description.Trim(), "\\s+", " ").Replace("|", "\\|", StringComparison.Ordinal);
            output.Append("| [").Append(package).Append("](../Sources/").Append(package).Append("/README.md) | ")
                .Append(text).Append(" |\n");
        }
        return output.ToString();
    }
}
