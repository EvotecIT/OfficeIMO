using System.Text.Json;
using System.Xml.Linq;
using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Web.Converter.Services;
using OfficeIMO.Workflows;
using Xunit;

namespace OfficeIMO.Web.Converter.Tests;

/// <summary>
/// Website/data/browser_tools.json drives the tool pages, the /convert/ directory and the engine wiring.
/// These tests keep it consistent with the engine catalogs, the lazy-load list, and the generated pages.
/// </summary>
public sealed class BrowserToolCatalogTests {
    private static readonly string WebsiteRoot = FindWebsiteRoot();
    private static readonly JsonElement Catalog = ReadData("browser_tools.json");
    private static IEnumerable<JsonElement> Tools => Catalog.GetProperty("tools").EnumerateArray();

    [Fact]
    public void ToolIdsAreUniqueUrlSlugsAndBelongToAGroup() {
        string[] ids = Tools.Select(static tool => tool.GetProperty("id").GetString()!).ToArray();
        Assert.Equal(ids.Length, ids.Distinct(StringComparer.Ordinal).Count());
        Assert.All(ids, id => Assert.Matches("^[a-z0-9]+(-[a-z0-9]+)*$", id));
        string[] groups = Catalog.GetProperty("groups").EnumerateArray().Select(static group => group.GetProperty("id").GetString()!).ToArray();
        Assert.All(Tools, tool => Assert.Contains(tool.GetProperty("group").GetString(), groups));
    }

    [Fact]
    public void EveryBrowserConversionRouteHasExactlyOneTool() {
        string[] targets = Tools.Where(static tool => Engine(tool).GetProperty("kind").GetString() == "convert")
            .Select(static tool => Engine(tool).GetProperty("target").GetString()!)
            .ToArray();
        Assert.Equal(
            ConversionRouteCatalog.All.Select(static route => route.Id).Order(StringComparer.Ordinal),
            targets.Order(StringComparer.Ordinal));
    }

    [Fact]
    public void ConversionToolsAcceptTheRouteExtensions() {
        foreach (JsonElement tool in Tools.Where(static tool => Engine(tool).GetProperty("kind").GetString() == "convert")) {
            var route = ConversionRouteCatalog.All.Single(route => route.Id == Engine(tool).GetProperty("target").GetString());
            Assert.Equal(
                route.Accept.Split(',').Order(StringComparer.Ordinal),
                Accept(tool).Order(StringComparer.Ordinal));
            Assert.Equal(route.InputKind == Models.ConversionInputKind.File ? "file" : "text", tool.GetProperty("input").GetProperty("kind").GetString());
        }
    }

    [Fact]
    public void EveryPdfWorkbenchOperationHasExactlyOneTool() {
        string[] targets = Tools.Where(static tool => Engine(tool).GetProperty("kind").GetString() == "pdf")
            .Select(static tool => Engine(tool).GetProperty("target").GetString()!)
            .ToArray();
        Assert.Equal(
            PdfToolCatalog.All.Select(static tool => tool.Id).Order(StringComparer.Ordinal),
            targets.Order(StringComparer.Ordinal));
    }

    [Fact]
    public void ToolsThatChangePagesOrContentCarryTheEngineConfirmation() {
        foreach (var definition in PdfToolCatalog.All.Where(static tool => tool.RequiresDestructiveConfirmation)) {
            JsonElement tool = Tools.Single(tool => Engine(tool).GetProperty("kind").GetString() == "pdf" && Engine(tool).GetProperty("target").GetString() == definition.Id);
            Assert.True(Engine(tool).TryGetProperty("confirm", out JsonElement confirm) && confirm.GetBoolean(), $"{definition.Id} must send the confirmation flag.");
        }
    }

    [Fact]
    public void CleanBeforeSharingToolAcceptsExactlyTheQualifiedFormats() {
        JsonElement tool = Tools.Single(static tool => Engine(tool).GetProperty("kind").GetString() == "share");
        Assert.Equal(OfficeProvenanceWorkflowCatalog.BrowserExtensions.Order(StringComparer.Ordinal), Accept(tool).Order(StringComparer.Ordinal));
    }

    [Fact]
    public void OptionValuesExistInTheEngineCatalogs() {
        foreach (JsonElement tool in Tools) {
            foreach (JsonElement option in tool.GetProperty("options").EnumerateArray()) {
                if (!option.TryGetProperty("choices", out JsonElement choices)) continue;
                string id = option.GetProperty("id").GetString()!;
                string[] values = choices.EnumerateArray().Select(static choice => choice.GetProperty("value").GetString()!).ToArray();
                Assert.Contains(option.GetProperty("default").GetString(), values);
                string kind = Engine(tool).GetProperty("kind").GetString()!;
                foreach (string value in values) {
                    switch (kind, id) {
                        case ("convert", "profile"):
                            Assert.Contains(value, BrowserPdfProfileCatalog.All.Select(static profile => profile.Id));
                            break;
                        case ("convert", "slides"):
                            Assert.Contains(value, BrowserPowerPointImportProfileCatalog.All.Select(static profile => profile.Id));
                            break;
                        case ("convert", "rows"):
                            Assert.Contains(value, new[] { "full", "preview" });
                            break;
                        case ("project", "output"):
                            Assert.True(OfficeIMO.Web.Converter.Engine.ProjectTool.SupportsOutput(value), $"Unsupported Project output '{value}'.");
                            break;
                        case ("pdf", "profile"):
                            Assert.True(Enum.TryParse(value, out PdfOptimizationProfile _), $"{value} is not a PdfOptimizationProfile.");
                            break;
                        case ("pdf", "rotation"):
                            Assert.Contains(value, new[] { "90", "180", "270" });
                            break;
                        case ("pdf", "paper"):
                            Assert.Contains(value, new[] { "a4", "letter", "image" });
                            break;
                        case ("pdf", "margin"):
                            Assert.Contains(value, new[] { "none", "small", "large" });
                            break;
                        case ("pdf", "position"):
                            Assert.Matches("^(top|bottom)-(left|center|right)$", value);
                            break;
                        case ("pdf", "format"):
                            Assert.Contains(value, new[] { "number", "number-of", "page", "page-of" });
                            break;
                        case ("pdf", "kind"):
                            Assert.Contains(value, new[] { "text", "picture" });
                            break;
                        case ("pdf", "color"):
                            Assert.Contains(value, new[] { "gray", "red", "blue" });
                            break;
                        case ("pdf", "size"):
                            Assert.Contains(value, new[] { "small", "medium", "large" });
                            break;
                        case ("pdf", "direction"):
                            Assert.Contains(value, new[] { "diagonal", "straight" });
                            break;
                        case ("pdf", "layer"):
                            Assert.Contains(value, new[] { "over", "behind" });
                            break;
                        default:
                            Assert.Fail($"{tool.GetProperty("id").GetString()} has an unchecked choice option '{id}'. Add it to this test.");
                            break;
                    }
                }
            }
        }
    }

    [Fact]
    public void EngineAssembliesAreAllMarkedForLazyLoading() {
        string project = Path.Combine(WebsiteRoot, "Apps", "OfficeIMO.Web.Converter", "OfficeIMO.Web.Converter.csproj");
        string[] lazy = XDocument.Load(project).Descendants("BlazorWebAssemblyLazyLoad")
            .Select(static element => element.Attribute("Include")!.Value)
            .ToArray();
        foreach (JsonElement tool in Tools) {
            foreach (JsonElement assembly in Engine(tool).GetProperty("assemblies").EnumerateArray()) {
                Assert.Contains(assembly.GetString(), lazy);
            }
        }
        // Every lazily loaded engine is used by at least one tool; otherwise it is dead weight in the publish output.
        string[] used = Tools.SelectMany(static tool => Engine(tool).GetProperty("assemblies").EnumerateArray().Select(static assembly => assembly.GetString()!)).Distinct().ToArray();
        Assert.All(lazy, assembly => Assert.Contains(assembly, used));
    }

    [Fact]
    public void NextStepsAndLegacyLinksPointAtRealTools() {
        string[] ids = Tools.Select(static tool => tool.GetProperty("id").GetString()!).ToArray();
        Assert.All(Tools, tool => Assert.All(tool.GetProperty("next").EnumerateArray(), next => Assert.Contains(next.GetString(), ids)));
        string[] legacy = Tools.SelectMany(static tool => tool.GetProperty("legacy").EnumerateArray().Select(static key => key.GetString()!)).ToArray();
        Assert.Equal(legacy.Length, legacy.Distinct(StringComparer.Ordinal).Count());
        foreach (var route in ConversionRouteCatalog.All) Assert.Contains("route=" + route.Id, legacy);
        foreach (var tool in PdfToolCatalog.All) Assert.Contains("workspace=pdf&tool=" + tool.Id, legacy);
        Assert.Contains("workspace=provenance", legacy);
    }

    [Fact]
    public void EveryToolHasAGeneratedPage() {
        string pages = Path.Combine(WebsiteRoot, "content", "browser");
        foreach (JsonElement tool in Tools) {
            string id = tool.GetProperty("id").GetString()!;
            string page = Path.Combine(pages, id + ".md");
            Assert.True(File.Exists(page), $"Missing content/browser/{id}.md. Run Website/scripts/Sync-BrowserToolPages.ps1.");
            string text = File.ReadAllText(page);
            Assert.Contains($"meta.tool: \"{id}\"", text, StringComparison.Ordinal);
            Assert.Contains($"title: \"{tool.GetProperty("title").GetString()}\"", text, StringComparison.Ordinal);
        }
        Assert.Equal(Tools.Count(), Directory.GetFiles(pages, "*.md").Length);
    }

    [Fact]
    public void ToolGuidesNameRealToolsAndStudioFeatures() {
        JsonElement guides = ReadData("browser_tool_guides.json").GetProperty("tools");
        string[] ids = Tools.Select(static tool => tool.GetProperty("id").GetString()!).ToArray();
        string[] features = ReadData("studio_features.json").GetProperty("groups").EnumerateArray()
            .SelectMany(static group => group.GetProperty("features").EnumerateArray())
            .Select(static feature => feature.GetProperty("id").GetString()!)
            .ToArray();
        foreach (JsonProperty guide in guides.EnumerateObject()) {
            Assert.Contains(guide.Name, ids);
            Assert.NotEmpty(guide.Value.GetProperty("limits").EnumerateArray());
            Assert.False(string.IsNullOrWhiteSpace(guide.Value.GetProperty("csharp").GetString()), guide.Name);
            if (guide.Value.TryGetProperty("studio", out JsonElement studio)) Assert.Contains(studio.GetProperty("feature").GetString(), features);
        }
    }

    [Fact]
    public void SamplesExistInTheEngineFolderOrAreLinkedForPublication() {
        string project = Path.Combine(WebsiteRoot, "Apps", "OfficeIMO.Web.Converter");
        string wwwroot = Path.Combine(project, "wwwroot");
        XElement[] linkedContent = XDocument.Load(Path.Combine(project, "OfficeIMO.Web.Converter.csproj"))
            .Descendants("Content")
            .Where(static item => item.Attribute("CopyToPublishDirectory")?.Value is "Always" or "PreserveNewest")
            .ToArray();
        foreach (JsonElement tool in Tools) {
            foreach (string key in new[] { "sample", "sampleSecond" }) {
                if (!tool.GetProperty("input").TryGetProperty(key, out JsonElement sample)) continue;
                string path = sample.GetString()!;
                bool linkedByProject = linkedContent.Any(item =>
                    item.Attribute("Link")?.Value.Replace('\\', '/') == "wwwroot/" + path &&
                    item.Attribute("Include") is XAttribute include &&
                    File.Exists(Path.Combine(project, include.Value.Replace('\\', Path.DirectorySeparatorChar))));
                Assert.True(linkedByProject || File.Exists(Path.Combine(wwwroot, path)), $"{tool.GetProperty("id").GetString()} {key} {path} is missing.");
            }
        }
    }

    private static JsonElement ReadData(string fileName) =>
        JsonDocument.Parse(File.ReadAllText(Path.Combine(WebsiteRoot, "data", fileName))).RootElement;

    private static JsonElement Engine(JsonElement tool) => tool.GetProperty("engine");

    private static string[] Accept(JsonElement tool) =>
        tool.GetProperty("input").GetProperty("accept").GetString()!.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

    private static string FindWebsiteRoot([CallerFilePath] string sourcePath = "") {
        string? directory = Path.GetDirectoryName(sourcePath);
        while (directory is not null) {
            if (File.Exists(Path.Combine(directory, "data", "browser_tools.json"))) return directory;
            string nested = Path.Combine(directory, "Website");
            if (File.Exists(Path.Combine(nested, "data", "browser_tools.json"))) return nested;
            directory = Path.GetDirectoryName(directory);
        }
        throw new InvalidOperationException("Website/data/browser_tools.json was not found above the test output folder.");
    }
}
