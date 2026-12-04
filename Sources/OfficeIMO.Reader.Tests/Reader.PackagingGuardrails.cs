using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderPackagingGuardrailTests {
    [Theory]
    [InlineData("Sources/OfficeIMO.Epub/OfficeIMO.Epub.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Archives/OfficeIMO.Reader.Archives.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Epub/OfficeIMO.Reader.Epub.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Html/OfficeIMO.Reader.Html.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Pdf/OfficeIMO.Reader.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Rtf/OfficeIMO.Reader.Rtf.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.AsciiDoc/OfficeIMO.Reader.AsciiDoc.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Latex/OfficeIMO.Reader.Latex.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Csv/OfficeIMO.Reader.Csv.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.DocBook/OfficeIMO.Reader.DocBook.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Opml/OfficeIMO.Reader.Opml.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Json/OfficeIMO.Reader.Json.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Xml/OfficeIMO.Reader.Xml.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Toml/OfficeIMO.Reader.Toml.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Yaml/OfficeIMO.Reader.Yaml.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.OneNote/OfficeIMO.Reader.OneNote.csproj")]
    public void ModularReaderProjects_RemainPackableAndPublishable(string relativeProjectPath) {
        var projectPath = Path.Combine(GetRepositoryRoot(), relativeProjectPath.Replace('/', Path.DirectorySeparatorChar));
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        var isPackableValues = document.Descendants(ns + "IsPackable")
            .Select(static e => (e.Value ?? string.Empty).Trim())
            .ToArray();
        var isPublishableValues = document.Descendants(ns + "IsPublishable")
            .Select(static e => (e.Value ?? string.Empty).Trim())
            .ToArray();

        Assert.Contains(isPackableValues, static value => string.Equals(value, "true", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(isPublishableValues, static value => string.Equals(value, "true", StringComparison.OrdinalIgnoreCase));
    }

    private static string GetRepositoryRoot() => RepositoryTestPaths.Find();
}
