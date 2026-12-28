using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class PackageDependencyGuardrailTests {
    private const string CurrentMarkdigVersion = "1.3.2";

    private static readonly string[] ForbiddenRenderingPackageIds = [
        "Aspose.Cells",
        "Aspose.PDF",
        "Aspose.Slides",
        "Aspose.Words",
        "Docnet.Core",
        "GemBox.Document",
        "GemBox.Pdf",
        "GemBox.Presentation",
        "GemBox.Spreadsheet",
        "Magick.NET-Q16-AnyCPU",
        "Magick.NET-Q8-AnyCPU",
        "Microsoft.Office.Interop.Excel",
        "Microsoft.Office.Interop.PowerPoint",
        "Microsoft.Office.Interop.Visio",
        "Microsoft.Office.Interop.Word",
        "Microsoft.Playwright",
        "PdfiumViewer",
        "PDFiumSharp",
        "PDFtoImage",
        "PuppeteerSharp",
        "Selenium.WebDriver",
        "SixLabors.ImageSharp",
        "SixLabors.Fonts",
        "SkiaSharp.Extended",
        "SkiaSharp",
        "SkiaSharp.Views",
        "Spire.Doc",
        "Spire.PDF",
        "Spire.Presentation",
        "Spire.XLS",
        "Syncfusion.DocIO.Net.Core",
        "Syncfusion.EJ2.PdfViewer",
        "Syncfusion.Pdf.Net.Core",
        "Syncfusion.PdfToImageConverter.Net",
        "Syncfusion.Presentation.Net.Core",
        "Syncfusion.XlsIO.Net.Core",
        "System.Drawing.Common"
    ];

    private static readonly string[] DocumentImageRenderingRoots = [
        "OfficeIMO.Core",
        "OfficeIMO.Excel",
        "OfficeIMO.Excel.Pdf",
        "OfficeIMO.Markdown.Pdf",
        "OfficeIMO.Pdf",
        "OfficeIMO.PowerPoint",
        "OfficeIMO.PowerPoint.Pdf",
        "OfficeIMO.Visio",
        "OfficeIMO.Word",
        "OfficeIMO.Word.Pdf"
    ];

    private static readonly string[] ForbiddenDocumentImageRenderingPackageIds = [
        ..ForbiddenRenderingPackageIds,
        "Microsoft.Office.Interop.Visio",
        "Microsoft.Web.WebView2"
    ];

    private static readonly string[] ForbiddenDocumentImageRenderingSourceTerms = [
        "Aspose.",
        "Excel.Application",
        "GemBox.",
        "ImageMagick.",
        "LibreOffice",
        "Microsoft.Office.Interop",
        "Microsoft.Playwright",
        "Microsoft.Web.WebView2",
        "Pdfium",
        "PDFium",
        "pdftocairo",
        "pdftoppm",
        "Poppler",
        "PowerPoint.Application",
        "PuppeteerSharp",
        "Selenium.",
        "SixLabors.",
        "SkiaSharp.",
        "soffice",
        "Spire.",
        "Syncfusion.",
        "System.Drawing.",
        "using System.Drawing;",
        "Visio.Application",
        "Word.Application"
    ];

    private static readonly Dictionary<string, HashSet<string>> ApprovedExternalCompatibilitySourceTerms =
        new(StringComparer.OrdinalIgnoreCase) {
            ["Sources/OfficeIMO.PowerPoint/PowerPointCompatibilityReport.cs"] =
                new HashSet<string>(["LibreOffice", "soffice"], StringComparer.OrdinalIgnoreCase),
            // Support ratings name the independent producers whose files back them.
            ["Sources/OfficeIMO.Core/Compatibility/OfficeConversionSupportAssessments.cs"] =
                new HashSet<string>(["LibreOffice"], StringComparer.OrdinalIgnoreCase)
        };

    [Fact]
    public void MarkdownParityTests_UseTheSameMarkdigBaseline() {
        string[] projectPaths = [
            "Sources/OfficeIMO.Shared.Tests/OfficeIMO.Shared.Tests.csproj",
            "Sources/OfficeIMO.Markdown.Tests/OfficeIMO.Markdown.Tests.csproj"
        ];

        foreach (var relativeProjectPath in projectPaths) {
            var projectPath = GetRepositoryPath(relativeProjectPath);
            Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

            Assert.Equal(CurrentMarkdigVersion, GetPackageReferenceVersion(projectPath, "Markdig"));
        }
    }

    [Fact]
    public void Projects_DoNotReferenceSixLaborsGraphicsPackages() {
        string[] forbiddenPackageIds = ["SixLabors.ImageSharp", "SixLabors.Fonts"];

        var projectFiles = Directory.EnumerateFiles(GetRepositoryRoot(), "*.csproj", SearchOption.AllDirectories)
            .Where(static path => !path.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase))
            .Where(static path => !path.Contains($"{Path.DirectorySeparatorChar}obj{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase))
            .Where(static path => !path.Contains($"{Path.DirectorySeparatorChar}Ignore{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase))
            .Where(static path => new FileInfo(path).Length > 0)
            .ToArray();

        var offenders = projectFiles
            .Where(projectPath => ProjectReferencesPackages(projectPath, forbiddenPackageIds).Any())
            .ToArray();

        Assert.Empty(offenders);
    }

    [Fact]
    public void Projects_DoNotReferenceExternalGraphicsPackages() {
        var offenders = EnumerateProjectFiles()
            .Where(static projectPath => !IsNonProductionProject(projectPath))
            .SelectMany(projectPath => ProjectReferencesPackages(projectPath, ForbiddenRenderingPackageIds)
                .Select(packageId => GetRepositoryRelativePath(projectPath) + " -> " + packageId))
            .ToArray();

        Assert.Empty(offenders);
    }

    [Fact]
    public void DocumentImageRenderingProjects_DoNotReferenceExternalRenderersOrAutomation() {
        var offenders = EnumerateDocumentImageRenderingProjectFiles()
            .SelectMany(projectPath => ProjectReferencesPackages(projectPath, ForbiddenDocumentImageRenderingPackageIds)
                .Select(packageId => GetRepositoryRelativePath(projectPath) + " -> " + packageId))
            .ToArray();

        Assert.Empty(offenders);
    }

    [Fact]
    public void DocumentImageRenderingPaths_StayFirstPartyAndDependencyFree() {
        var sourceOffenders = new List<string>();
        foreach (string sourceFile in EnumerateDocumentImageRenderingSourceFiles()) {
            string source = File.ReadAllText(sourceFile);
            string relativePath = GetRepositoryRelativePath(sourceFile).Replace('\\', '/');
            foreach (string forbiddenTerm in ForbiddenDocumentImageRenderingSourceTerms) {
                if (ContainsForbiddenDocumentImageRenderingSourceTerm(source, forbiddenTerm) &&
                    !IsApprovedExternalCompatibilitySourceTerm(relativePath, forbiddenTerm)) {
                    sourceOffenders.Add(relativePath + " -> " + forbiddenTerm);
                }
            }
        }

        Assert.Empty(sourceOffenders);
    }

    [Fact]
    public void ImageExportCapabilityManifest_StaysFirstPartyAndPlanningFree() {
        string manifestPath = GetRepositoryPath("Docs/officeimo.image-export-gap-manifest.json");
        Assert.True(File.Exists(manifestPath), "Image export gap manifest is missing: " + manifestPath);

        using JsonDocument document = JsonDocument.Parse(File.ReadAllText(manifestPath));
        JsonElement root = document.RootElement;

        Assert.Equal(2, root.GetProperty("schemaVersion").GetInt32());
        Assert.Equal("first-party-only", root.GetProperty("runtimeDependencyPolicy").GetString());
        JsonElement workstreams = root.GetProperty("workstreams");
        Assert.True(workstreams.GetArrayLength() >= 5, "Image export evidence should cover the main document and QA owners.");

        var ids = new HashSet<string>(StringComparer.Ordinal);
        foreach (JsonElement workstream in workstreams.EnumerateArray()) {
            string id = workstream.GetProperty("id").GetString() ?? string.Empty;
            string owner = workstream.GetProperty("owner").GetString() ?? string.Empty;
            string policy = workstream.GetProperty("runtimeDependencyPolicy").GetString() ?? string.Empty;
            string currentContract = workstream.GetProperty("currentContract").GetString() ?? string.Empty;
            string boundary = workstream.GetProperty("boundary").GetString() ?? string.Empty;
            string[] evidence = workstream.GetProperty("evidence")
                .EnumerateArray()
                .Select(item => item.GetString() ?? string.Empty)
                .ToArray();

            Assert.False(string.IsNullOrWhiteSpace(id), "Every image export workstream needs an id.");
            Assert.True(ids.Add(id), "Image export evidence ids must be unique: " + id);
            Assert.StartsWith("OfficeIMO.", owner, StringComparison.Ordinal);
            Assert.Equal("first-party-only", policy);
            Assert.False(string.IsNullOrWhiteSpace(currentContract), "Workstream '" + id + "' needs a current contract.");
            Assert.False(string.IsNullOrWhiteSpace(boundary), "Workstream '" + id + "' needs a current boundary.");
            Assert.NotEmpty(evidence);
            Assert.Equal(evidence.Length, evidence.Distinct(StringComparer.Ordinal).Count());
            Assert.All(evidence, relativePath => {
                Assert.False(string.IsNullOrWhiteSpace(relativePath), "Workstream '" + id + "' contains an empty evidence path.");
                Assert.DoesNotContain("..", relativePath, StringComparison.Ordinal);
                Assert.True(File.Exists(GetRepositoryPath(relativePath)), "Workstream '" + id + "' evidence is missing: " + relativePath);
            });
            Assert.False(workstream.TryGetProperty("status", out _), "Planning status belongs in Docs/Roadmap, not the capability manifest.");
            Assert.False(workstream.TryGetProperty("nextSlices", out _), "Open slices belong in Docs/Roadmap, not the capability manifest.");
        }
    }

    [Theory]
    [InlineData("Sources/OfficeIMO.Word.Rtf/OfficeIMO.Word.Rtf.csproj")]
    [InlineData("Sources/OfficeIMO.Rtf.Pdf/OfficeIMO.Rtf.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Word.Pdf/OfficeIMO.Word.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Excel.Pdf/OfficeIMO.Excel.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Markdown.Pdf/OfficeIMO.Markdown.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.PowerPoint.Pdf/OfficeIMO.PowerPoint.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Visio.Pdf/OfficeIMO.Visio.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Html.Pdf/OfficeIMO.Html.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Pdf/OfficeIMO.Reader.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Rtf/OfficeIMO.Reader.Rtf.csproj")]
    public void DependencyLightProjects_HaveNoPackageReferences(string relativeProjectPath) {
        var projectPath = GetRepositoryPath(relativeProjectPath);
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        var references = document
            .Descendants(ns + "PackageReference")
            .Select(static e => (string?)e.Attribute("Include") ?? string.Empty)
            .Where(static include => !string.IsNullOrWhiteSpace(include))
            .ToArray();

        Assert.Empty(references);
    }

    /// <summary>Format adapters that don't render pages must not bring the PDF engine to their users.</summary>
    [Theory]
    [InlineData("OfficeIMO.Word.OpenDocument")]
    [InlineData("OfficeIMO.Word.GoogleDocs")]
    public void AdaptersWithoutPageRendering_DoNotReachThePdfEngine(string projectName) {
        string[] reached = ProjectClosure(GetSourcePath(projectName + "/" + projectName + ".csproj"))
            .Select(Path.GetFileNameWithoutExtension)
            .Where(name => name is "OfficeIMO.Pdf" or "OfficeIMO.Word.Pdf")
            .ToArray()!;

        Assert.Empty(reached);
    }

    [Fact]
    public void Core_OnlyReferencesTheCodePageCompatibilityPackageOnLegacyTargets() {
        var projectPath = GetRepositoryPath("Sources/OfficeIMO.Core/OfficeIMO.Core.csproj");
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;
        var reference = Assert.Single(document.Descendants(ns + "PackageReference"));

        Assert.Equal("System.Text.Encoding.CodePages", (string?)reference.Attribute("Include"));
        Assert.Equal("10.0.16", (string?)reference.Attribute("Version"));
        Assert.Equal(
            "'$(TargetFramework)' == 'net472' Or '$(TargetFramework)' == 'netstandard2.0'",
            (string?)reference.Parent?.Attribute("Condition"));
    }

    [Fact]
    public void PdfCore_OnlyReferencesTheMemoryCompatibilityPackageOnLegacyTargets() {
        var projectPath = GetRepositoryPath("Sources/OfficeIMO.Pdf/OfficeIMO.Pdf.csproj");
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;
        var reference = Assert.Single(document.Descendants(ns + "PackageReference"));

        Assert.Equal("System.Memory", (string?)reference.Attribute("Include"));
        Assert.Equal("4.6.3", (string?)reference.Attribute("Version"));
        Assert.Equal(
            "'$(TargetFramework)' == 'net472' Or '$(TargetFramework)' == 'netstandard2.0'",
            (string?)reference.Parent?.Attribute("Condition"));
    }

    [Fact]
    public void RtfCore_OnlyReferencesTheCodePageCompatibilityPackage() {
        var projectPath = GetRepositoryPath("Sources/OfficeIMO.Rtf/OfficeIMO.Rtf.csproj");
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;
        var references = document
            .Descendants(ns + "PackageReference")
            .Select(static element => new {
                Id = (string?)element.Attribute("Include") ?? string.Empty,
                Version = (string?)element.Attribute("Version") ?? string.Empty
            })
            .ToArray();

        var reference = Assert.Single(references);
        Assert.Equal("System.Text.Encoding.CodePages", reference.Id);
        Assert.Equal("10.0.16", reference.Version);
    }

    [Fact]
    public void Email_DeclaresTheCodePageCompatibilityPackageItUsesDirectly() {
        var projectPath = GetRepositoryPath("Sources/OfficeIMO.Email/OfficeIMO.Email.csproj");
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;
        var references = document
            .Descendants(ns + "PackageReference")
            .Select(static element => new {
                Id = (string?)element.Attribute("Include") ?? string.Empty,
                Version = (string?)element.Attribute("Version") ?? string.Empty
            })
            .ToArray();

        var reference = Assert.Single(references);
        Assert.Equal("System.Text.Encoding.CodePages", reference.Id);
        Assert.Equal("10.0.16", reference.Version);
    }

    [Theory]
    [InlineData("Sources/OfficeIMO.Examples/OfficeIMO.Examples.csproj")]
    [InlineData("Sources/OfficeIMO.Excel.Benchmarks.LegacyEpPlus/OfficeIMO.Excel.Benchmarks.LegacyEpPlus.csproj")]
    public void RepositoryExecutablesAndBenchmarks_AreNotPublishedAsLibraryPackages(string relativeProjectPath) {
        var projectPath = GetRepositoryPath(relativeProjectPath);
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        Assert.Equal("Exe", (string?)document.Descendants(ns + "OutputType").Single());
        Assert.Equal("false", (string?)document.Descendants(ns + "IsPackable").Single());
    }

    [Fact]
    public void Examples_UseOnlyPublicLibraryApis() {
        string examplesRoot = GetSourcePath("OfficeIMO.Examples");
        string[] internalNamespaceReferences = Directory
            .EnumerateFiles(examplesRoot, "*.cs", SearchOption.AllDirectories)
            .Where(static path => !ContainsBuildOutput(path))
            .Where(path => File.ReadAllText(path).Contains("OfficeIMO.Core.Internal", StringComparison.Ordinal))
            .Select(GetRepositoryRelativePath)
            .ToArray();
        Assert.Empty(internalNamespaceReferences);

        Assert.Empty(FindFriendGrants("OfficeIMO.Examples"));
    }

    [Fact]
    public void PowerShellModule_UsesOnlyPublicLibraryApis() {
        // The PowerPoint DSL still composes slides through the engine's internal layout materialization; it is the one grant left.
        Assert.Equal(new[] { "Sources/OfficeIMO.PowerPoint/OfficeIMO.PowerPoint.csproj" }, FindFriendGrants("PSWriteOffice"));
    }

    /// <summary>Library sources and project files that grant <paramref name="friend"/> access to their internals.</summary>
    private static string[] FindFriendGrants(string friend) => Directory
        .EnumerateDirectories(GetRepositoryPath("Sources"))
        .SelectMany(project => Directory.EnumerateFiles(project, "*.*", SearchOption.AllDirectories))
        .Where(static path => !ContainsBuildOutput(path) && (path.EndsWith(".cs", StringComparison.Ordinal) || path.EndsWith(".csproj", StringComparison.Ordinal)))
        .Where(path => File.ReadAllText(path) is var text &&
            (text.Contains("InternalsVisibleTo(\"" + friend + "\")", StringComparison.Ordinal) ||
             text.Contains("<InternalsVisibleTo Include=\"" + friend + "\"", StringComparison.Ordinal)))
        .Select(GetRepositoryRelativePath)
        .OrderBy(static path => path, StringComparer.Ordinal)
        .ToArray();

    [Fact]
    public void RtfHtmlBridge_IsOwnedByDedicatedPackage() {
        var projectPath = GetRepositoryPath("Sources/OfficeIMO.Html.Rtf/OfficeIMO.Html.Rtf.csproj");
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);
        Assert.False(Directory.Exists(GetSourcePath("OfficeIMO.Rtf.Html")), "Retired RTF HTML project folder should not be restored.");

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        Assert.Equal("OfficeIMO.Html.Rtf", ResolvePackageId(projectPath));
        Assert.Equal("OfficeIMO.Html.Rtf", typeof(OfficeIMO.Html.HtmlRtfExportOptions).Assembly.GetName().Name);

        var exportedTypeNames = typeof(OfficeIMO.Html.HtmlRtfExportOptions)
            .Assembly
            .GetExportedTypes()
            .Select(static type => type.FullName ?? type.Name)
            .ToArray();

        Assert.Contains("OfficeIMO.Html.HtmlRtfExportOptions", exportedTypeNames);
        Assert.Contains("OfficeIMO.Html.RtfHtmlExportOptions", exportedTypeNames);
        Assert.DoesNotContain(exportedTypeNames, static typeName => typeName.StartsWith("OfficeIMO.Rtf.Html.", StringComparison.Ordinal));

        var projectReferences = document
            .Descendants(ns + "ProjectReference")
            .Select(static e => NormalizeProjectPath((string?)e.Attribute("Include")))
            .ToArray();

        Assert.Contains(projectReferences, static include => include.EndsWith("OfficeIMO.Html/OfficeIMO.Html.csproj", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(projectReferences, static include => include.EndsWith("OfficeIMO.Rtf/OfficeIMO.Rtf.csproj", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(projectReferences, static include => include.Contains("OfficeIMO.Rtf.Html", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void HtmlPackage_DoesNotOwnOptionalFormatBridges() {
        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Html/OfficeIMO.Html.csproj");
        string[] references = GetProjectReferences(projectPath);

        Assert.Equal([
            "../OfficeIMO.Core/OfficeIMO.Core.csproj",
            "../OfficeIMO.Html.Core/OfficeIMO.Html.Core.csproj",
            "../OfficeIMO.Html.AngleSharp/OfficeIMO.Html.AngleSharp.csproj"
        ], references);
        Assert.DoesNotContain(references, static reference => reference.Contains("OfficeIMO.Email", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(references, static reference => reference.Contains("OfficeIMO.Rtf", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(references, static reference => reference.Contains("OfficeIMO.Mhtml", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(references, static reference => reference.Contains("OfficeIMO.Pdf", StringComparison.OrdinalIgnoreCase));
    }

    [Theory]
    [InlineData("Sources/OfficeIMO.Html.Rtf/OfficeIMO.Html.Rtf.csproj", "OfficeIMO.Core", "OfficeIMO.Html", "OfficeIMO.Rtf")]
    [InlineData("Sources/OfficeIMO.Mhtml/OfficeIMO.Mhtml.csproj", "OfficeIMO.Core", "OfficeIMO.Email", "OfficeIMO.Html")]
    [InlineData("Sources/OfficeIMO.Email.Html/OfficeIMO.Email.Html.csproj", "OfficeIMO.Email", "OfficeIMO.Html", "OfficeIMO.Html.Rtf")]
    [InlineData("Sources/OfficeIMO.Email.Pdf/OfficeIMO.Email.Pdf.csproj", "OfficeIMO.Core", "OfficeIMO.Email", "OfficeIMO.Email.Html", "OfficeIMO.Html", "OfficeIMO.Html.Pdf")]
    [InlineData("Sources/OfficeIMO.Mhtml.Pdf/OfficeIMO.Mhtml.Pdf.csproj", "OfficeIMO.Core", "OfficeIMO.Html.Pdf", "OfficeIMO.Mhtml", "OfficeIMO.Pdf")]
    public void OptionalHtmlBridges_DeclareOnlyTheirOwningEdges(string relativeProjectPath, params string[] expectedProjects) {
        string[] references = GetProjectReferences(GetRepositoryPath(relativeProjectPath));

        Assert.Equal(expectedProjects.Length, references.Length);
        Assert.All(expectedProjects, project => Assert.Contains(
            $"../{project}/{project}.csproj",
            references,
            StringComparer.Ordinal));
    }

    [Fact]
    public void BrowserPdfBridge_IsExplicitAndDoesNotChangeTheManagedHtmlPdfDependencyBoundary() {
        string bridgeProject = GetRepositoryPath("Sources/OfficeIMO.Html.Pdf.Browser/OfficeIMO.Html.Pdf.Browser.csproj");

        Assert.Equal(
            ["../OfficeIMO.Core/OfficeIMO.Core.csproj", "../OfficeIMO.Pdf/OfficeIMO.Pdf.csproj", "$(HtmlTinkerXProjectPath)"],
            GetProjectReferences(bridgeProject));
        // System.Text.Json is a .NET Framework floor over the version HtmlTinkerX brings, which has a
        // known advisory. It goes away once HtmlTinkerX itself depends on a fixed System.Text.Json.
        Assert.Equal(["HtmlTinkerX", "System.Text.Json"], GetPackageReferences(bridgeProject));
        Assert.Empty(GetPackageReferences(GetRepositoryPath("Sources/OfficeIMO.Html.Pdf/OfficeIMO.Html.Pdf.csproj")));
    }

    [Fact]
    public void OcrProjects_KeepFormatAndProviderDependenciesSeparated() {
        // The OCR contracts share only Core, for the common diagnostic severity and contract.
        AssertProjectReferences("Sources/OfficeIMO.Ocr/OfficeIMO.Ocr.csproj", "OfficeIMO.Core");
        Assert.Empty(GetPackageReferences(GetRepositoryPath("Sources/OfficeIMO.Ocr/OfficeIMO.Ocr.csproj")));

        AssertProjectReferences(
            "Sources/OfficeIMO.Ocr.Process/OfficeIMO.Ocr.Process.csproj",
            "OfficeIMO.Ocr");
        AssertProjectReferences(
            "Sources/OfficeIMO.Ocr.Tesseract/OfficeIMO.Ocr.Tesseract.csproj",
            "OfficeIMO.Ocr",
            "OfficeIMO.Ocr.Process");
        AssertProjectReferences(
            "Sources/OfficeIMO.Reader.Ocr/OfficeIMO.Reader.Ocr.csproj",
            "OfficeIMO.Ocr",
            "OfficeIMO.Reader.Core");
        AssertProjectReferences(
            "Sources/OfficeIMO.Pdf.Ocr/OfficeIMO.Pdf.Ocr.csproj",
            "OfficeIMO.Core",
            "OfficeIMO.Ocr",
            "OfficeIMO.Pdf");
    }

    [Fact]
    public void CoreFoundation_UsesTheConsolidatedPackageIdentity() {
        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Core/OfficeIMO.Core.csproj");

        Assert.Equal("OfficeIMO.Core", ResolvePackageId(projectPath));
    }

    [Fact]
    public void CoreOwnedFoundationKernels_RemainInCore() {
        Assert.False(Directory.Exists(GetSourcePath("OfficeIMO.Shared")));

        string[] expectedDrawingOwnedFiles = [
            "ObjectDataHelpers.cs",
            "OfficeEncryption.cs",
            "OfficeFileConversion.cs",
            "Ole/OfficeOlePropertySetReader.cs",
            "Packaging/OfficeArchiveSafety.cs",
            "Streams/NonDisposingMemoryStream.cs"
        ];
        Assert.All(expectedDrawingOwnedFiles, relativePath =>
            Assert.True(
                File.Exists(GetRepositoryPath("Sources/OfficeIMO.Core/Internal/" + relativePath)),
                "Core-owned foundation file is missing: " + relativePath));

        string[] linkedFoundationSources = EnumerateProjectFiles()
            .SelectMany(projectPath => XDocument.Load(projectPath)
                .Descendants()
                .Where(static element => element.Name.LocalName == "Compile")
                .Select(element => new {
                    Project = GetRepositoryRelativePath(projectPath),
                    Include = NormalizeProjectPath((string?)element.Attribute("Include"))
                }))
            .Where(static item => item.Include.Contains("OfficeIMO.Core/Internal", StringComparison.OrdinalIgnoreCase)
                || item.Include.Contains("OfficeIMO.Shared/", StringComparison.OrdinalIgnoreCase))
            .Select(static item => item.Project + " -> " + item.Include)
            .ToArray();

        Assert.Empty(linkedFoundationSources);
    }

    [Fact]
    public void SharedSource_IsLimitedToApprovedInternalInfrastructure() {
        string sharedSourceRoot = GetSourcePath("OfficeIMO.SharedSource");
        string[] files = Directory.EnumerateFiles(sharedSourceRoot, "*.cs", SearchOption.AllDirectories)
            .Select(GetRepositoryRelativePath)
            .OrderBy(static path => path, StringComparer.OrdinalIgnoreCase)
            .ToArray();

        // Native chart codecs are one approved internal owner, split by semantic
        // responsibility. Their implementation files must never expose public types.
        string[] chartFiles = files.Where(static path => path.StartsWith(
            "Sources/OfficeIMO.SharedSource/OpenXml/OfficeOpenXmlChart", StringComparison.Ordinal)).ToArray();
        foreach (string path in chartFiles) {
            string source = File.ReadAllText(GetRepositoryPath(path));
            Assert.Contains("namespace OfficeIMO.OpenXml.Internal", source, StringComparison.Ordinal);
            Assert.DoesNotMatch(@"(?m)^\s*public\s+(?:(?:sealed|static|partial|abstract|readonly)\s+)*(?:class|struct|enum|interface|record)\b", source);
        }
        files = files.Except(chartFiles, StringComparer.Ordinal).ToArray();

        Assert.Equal(
            new[] {
                "Sources/OfficeIMO.SharedSource/Charts/OfficeChartTypeName.cs",
                "Sources/OfficeIMO.SharedSource/Compatibility/ArgumentExceptions/ArgumentExceptionPolyfill.cs",
                "Sources/OfficeIMO.SharedSource/Compatibility/ArgumentExceptions/ArgumentNullExceptionPolyfill.cs",
                "Sources/OfficeIMO.SharedSource/Compatibility/ArgumentExceptions/ArgumentOutOfRangeExceptionPolyfill.cs",
                "Sources/OfficeIMO.SharedSource/Compatibility/ArgumentExceptions/EmbeddedAttributes.cs",
                "Sources/OfficeIMO.SharedSource/Compatibility/ArgumentExceptions/ObjectDisposedExceptionPolyfill.cs",
                "Sources/OfficeIMO.SharedSource/Compatibility/TrimmingAttributes.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundDocumentDetector.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFile.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFileEntry.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFileReader.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFileReader.Inspection.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFileReader.Selective.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFileReader.Session.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFileReader.SessionAllocation.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFileReader.Stream.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundFileWriter.cs",
                "Sources/OfficeIMO.SharedSource/Compound/OfficeCompoundWriterLayout.cs",
                "Sources/OfficeIMO.SharedSource/Html/HtmlWebAddress.cs",
                "Sources/OfficeIMO.SharedSource/Invoicing/InvoicePreservedXml.cs",
                "Sources/OfficeIMO.SharedSource/Invoicing/InvoiceProfile.cs",
                "Sources/OfficeIMO.SharedSource/Invoicing/InvoiceProfileDeclaration.cs",
                "Sources/OfficeIMO.SharedSource/Invoicing/InvoiceProfiles.cs",
                "Sources/OfficeIMO.SharedSource/Invoicing/InvoiceSourceFieldException.cs",
                "Sources/OfficeIMO.SharedSource/Invoicing/InvoiceSyntax.cs",
                "Sources/OfficeIMO.SharedSource/Invoicing/InvoiceXml.cs",
                "Sources/OfficeIMO.SharedSource/Invoicing/InvoiceXmlOutputStream.cs",
                "Sources/OfficeIMO.SharedSource/IO/OfficeFileCommitClaim.cs",
                "Sources/OfficeIMO.SharedSource/IO/OfficeStableFileRead.cs",
                "Sources/OfficeIMO.SharedSource/IO/PooledUtf8TextWriter.Bytes.cs",
                "Sources/OfficeIMO.SharedSource/IO/PooledUtf8TextWriter.cs",
                "Sources/OfficeIMO.SharedSource/IO/StructuredInputWindow.cs",
                "Sources/OfficeIMO.SharedSource/Numerics/OfficeDecimalConversion.cs",
                "Sources/OfficeIMO.SharedSource/Numerics/OfficeRounding.cs",
                "Sources/OfficeIMO.SharedSource/Numerics/OfficeRoundTripNumberText.cs",
                "Sources/OfficeIMO.SharedSource/Numerics/OfficeRoundTripNumberText.Parse.cs",
                "Sources/OfficeIMO.SharedSource/Numerics/OfficeRoundTripText.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/IOfficeChartPart.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeChartOpenXmlViews.Generated.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeChartXml.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeDrawingColorTransforms.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeDrawingGeometryReader.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeMathText.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeOpenXmlThemeColorResolver.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeSmartArtDrawing.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeXmlNode.cs",
                "Sources/OfficeIMO.SharedSource/OpenXml/OfficeXmlThemeColors.cs",
                "Sources/OfficeIMO.SharedSource/Packaging/OfficeCrc32Combine.cs",
                "Sources/OfficeIMO.SharedSource/Packaging/OfficeDeflateEncoder.cs",
                "Sources/OfficeIMO.SharedSource/Packaging/OfficeZipWriter.cs",
                "Sources/OfficeIMO.SharedSource/Processes/OfficeProcessArguments.cs",
                "Sources/OfficeIMO.SharedSource/Processes/OfficeUnixProcessGroup.cs",
                "Sources/OfficeIMO.SharedSource/Processes/OfficeWindowsProcessJob.cs",
                "Sources/OfficeIMO.SharedSource/Processes/OfficeWindowsSuspendedProcess.cs",
                "Sources/OfficeIMO.SharedSource/Query/StructuredQuery.cs",
                "Sources/OfficeIMO.SharedSource/Reader/OfficeDocumentModelReaderMapping.cs",
                "Sources/OfficeIMO.SharedSource/Serialization/OfficeTextHash.cs",
                "Sources/OfficeIMO.SharedSource/Serialization/SerializerTypeShapes.cs",
                "Sources/OfficeIMO.SharedSource/SerializerGeneration/SerializerContextEmitter.cs",
                "Sources/OfficeIMO.SharedSource/SerializerGeneration/SerializerContextParser.cs",
                "Sources/OfficeIMO.SharedSource/SerializerGeneration/SerializerFormat.cs",
                "Sources/OfficeIMO.SharedSource/SerializerGeneration/SerializerGenerationResult.cs"
            },
            files);
    }

    [Fact]
    public void SharedOpenXmlSource_NamesNeitherTheSdkNorSystemIOPackaging() {
        // Shared code that still works on Open XML SDK packages lives in OpenXmlSdk/, which only tests compile.
        string root = GetRepositoryPath("Sources/OfficeIMO.SharedSource/OpenXml");
        foreach (string file in Directory.EnumerateFiles(root, "*.cs", SearchOption.AllDirectories)) {
            string source = File.ReadAllText(file);
            Assert.DoesNotMatch(@"\bDocumentFormat\.OpenXml\b", source);
            Assert.DoesNotMatch(@"\bSystem\.IO\.Packaging\b", source);
        }
    }

    [Theory]
    [InlineData("Sources/OfficeIMO.Csv/OfficeIMO.Csv.csproj")]
    [InlineData("Sources/OfficeIMO.Email/OfficeIMO.Email.csproj")]
    [InlineData("Sources/OfficeIMO.OpenDocument/OfficeIMO.OpenDocument.csproj")]
    [InlineData("Sources/OfficeIMO.Rtf/OfficeIMO.Rtf.csproj")]
    [InlineData("Sources/OfficeIMO.Word/OfficeIMO.Word.csproj")]
    [InlineData("Sources/OfficeIMO.Excel/OfficeIMO.Excel.csproj")]
    [InlineData("Sources/OfficeIMO.Visio/OfficeIMO.Visio.csproj")]
    [InlineData("Sources/OfficeIMO.Pdf/OfficeIMO.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.PowerPoint.Pdf/OfficeIMO.PowerPoint.Pdf.csproj")]
    [InlineData("Sources/OfficeIMO.Word.Html/OfficeIMO.Word.Html.csproj")]
    [InlineData("Sources/OfficeIMO.Word.Markdown/OfficeIMO.Word.Markdown.csproj")]
    public void SharedFoundationConsumers_ReferenceOfficeImoCore(string relativeProjectPath) {
        var projectPath = GetRepositoryPath(relativeProjectPath);
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        var references = document
            .Descendants(ns + "ProjectReference")
            .Select(static e => NormalizeProjectPath((string?)e.Attribute("Include")))
            .Where(static include => include.EndsWith("OfficeIMO.Core/OfficeIMO.Core.csproj", StringComparison.OrdinalIgnoreCase))
            .ToArray();

        Assert.Single(references);
    }

    [Fact]
    public void ExcelCore_DoesNotReferenceCsvPackages() {
        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Excel/OfficeIMO.Excel.csproj");
        string[] references = GetProjectReferences(projectPath);

        Assert.DoesNotContain(references, reference => reference.EndsWith("OfficeIMO.Csv/OfficeIMO.Csv.csproj", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(references, reference => reference.EndsWith("OfficeIMO.Reader.Csv/OfficeIMO.Reader.Csv.csproj", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void ExcelCsvAdapter_IsTheOnlyExcelCsvPackageBoundary() {
        string adapterPath = GetRepositoryPath("Sources/OfficeIMO.Excel.Csv/OfficeIMO.Excel.Csv.csproj");
        string[] adapterReferences = GetProjectReferences(adapterPath);

        Assert.Equal(2, adapterReferences.Length);
        Assert.Contains(adapterReferences, reference => reference.EndsWith("OfficeIMO.Csv/OfficeIMO.Csv.csproj", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(adapterReferences, reference => reference.EndsWith("OfficeIMO.Excel/OfficeIMO.Excel.csproj", StringComparison.OrdinalIgnoreCase));
        Assert.Empty(GetPackageReferences(adapterPath));

        string readerPath = GetRepositoryPath("Sources/OfficeIMO.Reader.Excel/OfficeIMO.Reader.Excel.csproj");
        string[] readerReferences = GetProjectReferences(readerPath);
        Assert.DoesNotContain(readerReferences, reference => reference.EndsWith("OfficeIMO.Csv/OfficeIMO.Csv.csproj", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void LegacyDocRuntime_StaysFirstPartyAndDependencyFree() {
        string[] forbiddenPackageIds = [
            "NPOI",
            "OpenMcdf",
            "ExcelDataReader",
            "Microsoft.Office.Interop.Word",
            "Microsoft.Office.Interop.Excel",
            "System.Data.OleDb"
        ];
        string[] forbiddenSourceTerms = [
            "NPOI",
            "OpenMcdf",
            "ExcelDataReader",
            "Microsoft.Office.Interop",
            "Word.Application",
            "LibreOffice",
            "soffice",
            "OleDb",
            "Jet.OLEDB",
            "ACE.OLEDB"
        ];

        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Word/OfficeIMO.Word.csproj");
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);
        var projectDocument = XDocument.Load(projectPath);
        var ns = projectDocument.Root?.Name.Namespace ?? XNamespace.None;

        string[] packageOffenders = projectDocument
            .Descendants(ns + "PackageReference")
            .Select(static element => (string?)element.Attribute("Include") ?? string.Empty)
            .Where(include => forbiddenPackageIds.Contains(include, StringComparer.OrdinalIgnoreCase))
            .ToArray();
        Assert.Empty(packageOffenders);

        string[] sourceRoots = [
            "Sources/OfficeIMO.Word/LegacyDoc",
            "Sources/OfficeIMO.Core/Internal/Compound"
        ];
        string[] sourceFiles = sourceRoots
            .Select(GetRepositoryPath)
            .Where(Directory.Exists)
            .SelectMany(root => Directory.EnumerateFiles(root, "*.cs", SearchOption.AllDirectories))
            .Concat(new[] {
                GetRepositoryPath("Sources/OfficeIMO.Word/WordDocument.LoadRouting.cs")
            })
            .Where(File.Exists)
            .ToArray();

        var sourceOffenders = new List<string>();
        foreach (string sourceFile in sourceFiles) {
            string source = File.ReadAllText(sourceFile);
            foreach (string forbiddenTerm in forbiddenSourceTerms) {
                if (source.Contains(forbiddenTerm, StringComparison.OrdinalIgnoreCase)) {
                    sourceOffenders.Add(GetRepositoryRelativePath(sourceFile) + " -> " + forbiddenTerm);
                }
            }
        }

        Assert.Empty(sourceOffenders);
    }

    public static IEnumerable<object[]> PdfConversionAdapters() {
        yield return new object[] {
            "Sources/OfficeIMO.Excel.Pdf/OfficeIMO.Excel.Pdf.csproj",
            new[] {
                "OfficeIMO.Excel/OfficeIMO.Excel.csproj",
                "OfficeIMO.Pdf/OfficeIMO.Pdf.csproj"
            }
        };
        yield return new object[] {
            "Sources/OfficeIMO.Word.Pdf/OfficeIMO.Word.Pdf.csproj",
            new[] {
                "OfficeIMO.Word/OfficeIMO.Word.csproj",
                "OfficeIMO.Pdf/OfficeIMO.Pdf.csproj"
            }
        };
        yield return new object[] {
            "Sources/OfficeIMO.PowerPoint.Pdf/OfficeIMO.PowerPoint.Pdf.csproj",
            new[] {
                "OfficeIMO.PowerPoint/OfficeIMO.PowerPoint.csproj",
                "OfficeIMO.Pdf/OfficeIMO.Pdf.csproj",
                "OfficeIMO.Core/OfficeIMO.Core.csproj"
            }
        };
    }

    [Theory]
    [MemberData(nameof(PdfConversionAdapters))]
    public void PdfConversionAdapters_StayThinOverDocumentAndPdfEngines(string relativeProjectPath, string[] expectedProjectReferences) {
        var projectPath = GetRepositoryPath(relativeProjectPath);
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        string[] projectReferences = GetProjectReferences(projectPath);
        foreach (var expectedReference in expectedProjectReferences) {
            Assert.Contains(
                projectReferences,
                reference => reference.EndsWith(NormalizeProjectPath(expectedReference), StringComparison.OrdinalIgnoreCase));
        }

        Assert.DoesNotContain(projectReferences, reference => reference.Contains("iText", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(projectReferences, reference => reference.Contains("PdfSharp", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void VisioPdf_DependsOnlyOnTheNeutralModelAndItsFormatEngines() {
        string[] references = GetProjectReferences(GetRepositoryPath("Sources/OfficeIMO.Visio.Pdf/OfficeIMO.Visio.Pdf.csproj"));

        Assert.Equal(
            [
                "../OfficeIMO.Core/OfficeIMO.Core.csproj",
                "../OfficeIMO.Pdf/OfficeIMO.Pdf.csproj",
                "../OfficeIMO.Visio/OfficeIMO.Visio.csproj"
            ],
            references);
        Assert.DoesNotContain(references, static reference =>
            reference.Contains("OfficeIMO.Reader", StringComparison.OrdinalIgnoreCase));
    }

    public static IEnumerable<object[]> OpenDocumentPdfAdapters() {
        yield return new object[] {
            "Sources/OfficeIMO.OpenDocument.Odt.Pdf/OfficeIMO.OpenDocument.Odt.Pdf.csproj",
            new[] { "OfficeIMO.Word.OpenDocument", "OfficeIMO.Word.Pdf", "OfficeIMO.Pdf.Word" },
            new[] { "OfficeIMO.Excel", "OfficeIMO.PowerPoint" }
        };
        yield return new object[] {
            "Sources/OfficeIMO.OpenDocument.Ods.Pdf/OfficeIMO.OpenDocument.Ods.Pdf.csproj",
            new[] { "OfficeIMO.Excel.OpenDocument", "OfficeIMO.Excel.Pdf", "OfficeIMO.Pdf.Excel" },
            new[] { "OfficeIMO.Word", "OfficeIMO.PowerPoint" }
        };
        yield return new object[] {
            "Sources/OfficeIMO.OpenDocument.Odp.Pdf/OfficeIMO.OpenDocument.Odp.Pdf.csproj",
            new[] { "OfficeIMO.PowerPoint.OpenDocument", "OfficeIMO.PowerPoint.Pdf", "OfficeIMO.Pdf.PowerPoint" },
            new[] { "OfficeIMO.Word", "OfficeIMO.Excel" }
        };
    }

    [Theory]
    [MemberData(nameof(OpenDocumentPdfAdapters))]
    public void FormatSpecificOpenDocumentPdfAdapters_DoNotReferenceSiblingOfficeStacks(
        string relativeProjectPath,
        string[] expectedOwners,
        string[] forbiddenStacks) {
        string[] references = GetProjectReferences(GetRepositoryPath(relativeProjectPath));

        Assert.Equal(expectedOwners.Length, references.Length);
        Assert.All(expectedOwners, owner =>
            Assert.Contains(references, reference =>
                reference.Contains("/" + owner + ".csproj", StringComparison.OrdinalIgnoreCase)));
        Assert.All(forbiddenStacks, forbidden =>
            Assert.DoesNotContain(references, reference =>
                reference.Contains("/" + forbidden, StringComparison.OrdinalIgnoreCase)));
    }

    [Fact]
    public void RenderingAdapters_DoNotDeclarePrivateRasterInfrastructure() {
        string[] renderingAdapterRoots = [
            "OfficeIMO.Excel",
            "OfficeIMO.Visio",
            "OfficeIMO.PowerPoint",
            "OfficeIMO.Excel.Pdf",
            "OfficeIMO.Word.Pdf",
            "OfficeIMO.PowerPoint.Pdf"
        ];
        string[] forbiddenTypeNames = [
            "PngRaster",
            "PngEncoder",
            "PngWriter",
            "PngDecoder",
            "RgbaImage",
            "RgbaCanvas",
            "RasterImage",
            "RasterRenderTarget"
        ];
        Regex forbiddenDeclaration = new(
            @"\b(class|struct)\s+(" + string.Join("|", forbiddenTypeNames.Select(Regex.Escape)) + @")\b",
            RegexOptions.CultureInvariant);

        var offenders = new List<string>();
        foreach (string root in renderingAdapterRoots) {
            string rootPath = GetSourcePath(root);
            if (!Directory.Exists(rootPath)) {
                continue;
            }

            foreach (string sourceFile in Directory.EnumerateFiles(rootPath, "*.cs", SearchOption.AllDirectories)) {
                if (sourceFile.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase) ||
                    sourceFile.Contains($"{Path.DirectorySeparatorChar}obj{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }

                string source = File.ReadAllText(sourceFile);
                Match match = forbiddenDeclaration.Match(source);
                if (match.Success) {
                    offenders.Add(GetRepositoryRelativePath(sourceFile) + " declares " + match.Groups[2].Value);
                }
            }
        }

        Assert.Empty(offenders);
    }

    [Theory]
    [InlineData("Sources/OfficeIMO.Reader.Core/OfficeIMO.Reader.Core.csproj")]
    [InlineData("Sources/OfficeIMO.Reader.Json/OfficeIMO.Reader.Json.csproj")]
    [InlineData("Sources/OfficeIMO.MarkdownRenderer/OfficeIMO.MarkdownRenderer.csproj")]
    [InlineData("Sources/OfficeIMO.MarkdownRenderer.SamplePlugin/OfficeIMO.MarkdownRenderer.SamplePlugin.csproj")]
    [InlineData("Sources/OfficeIMO.GoogleWorkspace/OfficeIMO.GoogleWorkspace.csproj")]
    [InlineData("Sources/OfficeIMO.Excel.GoogleSheets/OfficeIMO.Excel.GoogleSheets.csproj")]
    [InlineData("Sources/OfficeIMO.Word.GoogleDocs/OfficeIMO.Word.GoogleDocs.csproj")]
    public void SystemTextJsonPackageReference_IsLimitedToNonInboxTargets(string relativeProjectPath) {
        var projectPath = GetRepositoryPath(relativeProjectPath);
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        var references = document
            .Descendants(ns + "PackageReference")
            .Where(static e => string.Equals((string?)e.Attribute("Include"), "System.Text.Json", StringComparison.Ordinal))
            .ToArray();

        Assert.Single(references);

        var parentItemGroup = references[0].Parent;
        Assert.NotNull(parentItemGroup);

        var condition = (string?)parentItemGroup!.Attribute("Condition");
        Assert.False(string.IsNullOrWhiteSpace(condition));
        Assert.Contains("netstandard2.0", condition!, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("net472", condition!, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("net10.0", condition!, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ReaderCore_HasNoFormatEngineProjectDependencies() {
        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Reader.Core/OfficeIMO.Reader.Core.csproj");

        Assert.Equal(["../OfficeIMO.Core/OfficeIMO.Core.csproj"], GetProjectReferences(projectPath));
        Assert.Equal(
            ["System.Text.Json"],
            GetPackageReferences(projectPath).Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
    }

    [Fact]
    public void ReaderEmail_IsTheSingleEmailAdapterPackage() {
        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Reader.Email/OfficeIMO.Reader.Email.csproj");
        string[] references = GetProjectReferences(projectPath);

        Assert.Equal(
            [
                "../OfficeIMO.Reader.Core/OfficeIMO.Reader.Core.csproj",
                "../OfficeIMO.Reader.Html/OfficeIMO.Reader.Html.csproj",
                "../OfficeIMO.Email/OfficeIMO.Email.csproj",
                "../OfficeIMO.Email.Html/OfficeIMO.Email.Html.csproj",
                "../OfficeIMO.Mhtml/OfficeIMO.Mhtml.csproj"
            ],
            references);
        Assert.False(File.Exists(GetSourcePath("OfficeIMO.Reader.EmailStore/OfficeIMO.Reader.EmailStore.csproj")));
        Assert.False(File.Exists(GetSourcePath("OfficeIMO.Reader.EmailAddressBook/OfficeIMO.Reader.EmailAddressBook.csproj")));
    }

    [Fact]
    public void ReaderImage_ExposesCoreAsARuntimeDependency() {
        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Reader.Image/OfficeIMO.Reader.Image.csproj");
        Assert.Equal(
            [
                "../OfficeIMO.Reader.Core/OfficeIMO.Reader.Core.csproj",
                "../OfficeIMO.Core/OfficeIMO.Core.csproj"
            ],
            GetProjectReferences(projectPath));

        XDocument document = XDocument.Load(projectPath);
        XNamespace ns = document.Root?.Name.Namespace ?? XNamespace.None;
        XElement drawingReference = Assert.Single(
            document.Descendants(ns + "ProjectReference"),
            static reference => string.Equals(
                ((string?)reference.Attribute("Include"))?.Replace('\\', '/'),
                "../OfficeIMO.Core/OfficeIMO.Core.csproj",
                StringComparison.Ordinal));
        string? privateAssets = (string?)drawingReference.Attribute("PrivateAssets") ??
            (string?)drawingReference.Element(ns + "PrivateAssets");
        Assert.True(string.IsNullOrWhiteSpace(privateAssets),
            "OfficeIMO.Core supplies runtime code used by Reader.Image and must remain visible in its NuGet dependency graph.");
    }

    [Fact]
    public void OfficeFormatReaderPackages_ExposeCoreAsARuntimeDependency() {
        string[] projectNames = [
            "OfficeIMO.Reader.Word",
            "OfficeIMO.Reader.Excel",
            "OfficeIMO.Reader.PowerPoint"
        ];

        foreach (string projectName in projectNames) {
            string projectPath = GetSourcePath($"{projectName}/{projectName}.csproj");
            XDocument document = XDocument.Load(projectPath);
            XNamespace ns = document.Root?.Name.Namespace ?? XNamespace.None;
            XElement drawingReference = Assert.Single(
                document.Descendants(ns + "ProjectReference"),
                static reference => string.Equals(
                    ((string?)reference.Attribute("Include"))?.Replace('\\', '/'),
                    "../OfficeIMO.Core/OfficeIMO.Core.csproj",
                    StringComparison.Ordinal));
            string? privateAssets = (string?)drawingReference.Attribute("PrivateAssets") ??
                (string?)drawingReference.Element(ns + "PrivateAssets");
            Assert.True(string.IsNullOrWhiteSpace(privateAssets),
                $"OfficeIMO.Core supplies runtime code used by {projectName} and must remain visible in its NuGet dependency graph.");
        }
    }

    [Fact]
    public void ReaderAll_ComposesReaderPackagesAndSharedArchiveOptions() {
        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Reader.All/OfficeIMO.Reader.All.csproj");
        string[] references = GetProjectReferences(projectPath);

        Assert.NotEmpty(references);
        const string archives = "../OfficeIMO.Archives/OfficeIMO.Archives.csproj";
        // ReaderAllOptions exposes ArchiveTraversalOptions directly; the owning package
        // must remain a visible dependency rather than relying on an adapter's transitives.
        Assert.Contains(archives, references, StringComparer.Ordinal);
        // The preset supplies these importers to the shared EPUB adapter. Modular EPUB entry points stay independent.
        const string comic = "../OfficeIMO.Comic/OfficeIMO.Comic.csproj";
        const string fb2 = "../OfficeIMO.Fb2/OfficeIMO.Fb2.csproj";
        const string mobi = "../OfficeIMO.Mobi/OfficeIMO.Mobi.csproj";
        Assert.Contains(comic, references, StringComparer.Ordinal);
        Assert.Contains(fb2, references, StringComparer.Ordinal);
        Assert.Contains(mobi, references, StringComparer.Ordinal);
        Assert.All(references.Where(reference => reference != archives && reference != comic && reference != fb2 && reference != mobi), reference =>
            Assert.StartsWith("../OfficeIMO.Reader.", reference, StringComparison.Ordinal));
        Assert.Contains("../OfficeIMO.Reader.Core/OfficeIMO.Reader.Core.csproj", references, StringComparer.Ordinal);
        Assert.Contains("../OfficeIMO.Reader.Email/OfficeIMO.Reader.Email.csproj", references, StringComparer.Ordinal);
        Assert.Contains("../OfficeIMO.Reader.Word/OfficeIMO.Reader.Word.csproj", references, StringComparer.Ordinal);
        Assert.Contains("../OfficeIMO.Reader.Excel/OfficeIMO.Reader.Excel.csproj", references, StringComparer.Ordinal);
        Assert.Contains("../OfficeIMO.Reader.PowerPoint/OfficeIMO.Reader.PowerPoint.csproj", references, StringComparer.Ordinal);
        Assert.Contains("../OfficeIMO.Reader.Markdown/OfficeIMO.Reader.Markdown.csproj", references, StringComparer.Ordinal);
        Assert.DoesNotContain(references, reference =>
            reference.Contains("OfficeIMO.Ocr", StringComparison.OrdinalIgnoreCase) ||
            reference.Contains("OfficeIMO.Reader.Ocr", StringComparison.OrdinalIgnoreCase) ||
            reference.Contains("OfficeIMO.Pdf.Ocr", StringComparison.OrdinalIgnoreCase));
        Assert.Empty(GetPackageReferences(projectPath));
    }

    [Fact]
    public void Security_IsTheNeutralSingleCmsOwner() {
        string projectPath = GetRepositoryPath("Sources/OfficeIMO.Security/OfficeIMO.Security.csproj");

        Assert.Equal(
            ["../OfficeIMO.Core/OfficeIMO.Core.csproj"],
            GetProjectReferences(projectPath));
        Assert.Equal(
            ["BouncyCastle.Cryptography", "System.Security.Cryptography.Xml", "System.Security.Cryptography.Pkcs"],
            GetPackageReferences(projectPath));
        Assert.False(File.Exists(GetSourcePath(
            "OfficeIMO.Pdf.Cryptography.Pkcs/OfficeIMO.Pdf.Cryptography.Pkcs.csproj")));
    }

    [Fact]
    public void DocumentPackages_ExposeSecurityOnlyThroughExplicitProviderOptIn() {
        foreach (string project in new[] { "OfficeIMO.Word", "OfficeIMO.Pdf", "OfficeIMO.Email" }) {
            string projectPath = GetSourcePath($"{project}/{project}.csproj");
            Assert.DoesNotContain(
                "../OfficeIMO.Security/OfficeIMO.Security.csproj",
                GetProjectReferences(projectPath),
                StringComparer.Ordinal);
            Assert.DoesNotContain(
                "BouncyCastle.Cryptography",
                GetPackageReferences(projectPath),
                StringComparer.OrdinalIgnoreCase);
            Assert.DoesNotContain(
                "System.Security.Cryptography.Xml",
                GetPackageReferences(projectPath),
                StringComparer.OrdinalIgnoreCase);
        }

        Assert.Contains(
            "../OfficeIMO.Security/OfficeIMO.Security.csproj",
            GetProjectReferences(GetRepositoryPath("Sources/OfficeIMO.Pdf.Tests/OfficeIMO.Pdf.Tests.csproj")),
            StringComparer.Ordinal);
        Assert.Contains(
            "../OfficeIMO.Security/OfficeIMO.Security.csproj",
            GetProjectReferences(GetRepositoryPath("Sources/OfficeIMO.Email.Tests/OfficeIMO.Email.Tests.csproj")),
            StringComparer.Ordinal);
        Assert.Contains(
            "../OfficeIMO.Security/OfficeIMO.Security.csproj",
            GetProjectReferences(GetRepositoryPath("Sources/OfficeIMO.Word.Tests/OfficeIMO.Word.Tests.csproj")),
            StringComparer.Ordinal);

        Assert.DoesNotContain(
            "../OfficeIMO.Security/OfficeIMO.Security.csproj",
            GetProjectReferences(GetRepositoryPath("Sources/OfficeIMO.All.AotSmoke/OfficeIMO.All.AotSmoke.csproj")),
            StringComparer.Ordinal);
        Assert.Contains(
            "../OfficeIMO.Security/OfficeIMO.Security.csproj",
            GetProjectReferences(GetRepositoryPath("Sources/OfficeIMO.Security.AotSmoke/OfficeIMO.Security.AotSmoke.csproj")),
            StringComparer.Ordinal);
    }

    [Theory]
    [InlineData("Sources/OfficeIMO.Csv/OfficeIMO.Csv.csproj")]
    [InlineData("Sources/OfficeIMO.Csv.Tests/OfficeIMO.Csv.Tests.csproj")]
    public void NetFrameworkReferenceAssemblies_AreLimitedToNet472(string relativeProjectPath) {
        var projectPath = GetRepositoryPath(relativeProjectPath);
        Assert.True(File.Exists(projectPath), "Project file is missing: " + projectPath);

        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        var references = document
            .Descendants(ns + "PackageReference")
            .Where(static e => string.Equals((string?)e.Attribute("Include"), "Microsoft.NETFramework.ReferenceAssemblies", StringComparison.Ordinal))
            .ToArray();

        Assert.Single(references);

        var parentItemGroup = references[0].Parent;
        Assert.NotNull(parentItemGroup);

        var condition = (string?)parentItemGroup!.Attribute("Condition");
        Assert.False(string.IsNullOrWhiteSpace(condition));
        Assert.Contains("net472", condition!, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("net10.0", condition!, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("netstandard2.0", condition!, StringComparison.OrdinalIgnoreCase);
    }

    // The 4.0 packages read and write Open XML through OfficeIMO's own package layer. Tests, benchmarks and build
    // tools may keep the SDK as an independent oracle; nothing a consumer installs may bring it in, through a project
    // reference or a NuGet dependency.
    [Fact]
    public void PackableProjects_DoNotDependOnTheOpenXmlSdk() =>
        AssertPackableProjectsDoNotReach("the Open XML SDK", IsOpenXmlSdkPackage);

    [Fact]
    public void PackableProjects_DoNotDependOnSystemIOPackaging() =>
        AssertPackableProjectsDoNotReach("System.IO.Packaging",
            static id => id.Equals("System.IO.Packaging", StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Fails when a packable project references a matching package, directly or through a project reference, or
    /// resolves one in its restored assets.
    /// </summary>
    private static void AssertPackableProjectsDoNotReach(string description, Func<string, bool> isPackage) {
        string[] packable = EnumerateProjectFiles()
            .Where(static path => !IsNonProductionProject(path) && !IsBuildOrWebsiteProject(path) && IsPackable(path))
            .ToArray();
        Assert.NotEmpty(packable);

        var violations = new List<string>();
        foreach (string project in packable) {
            foreach (string reached in ProjectClosure(project)) {
                foreach (string package in GetPackageReferences(reached).Where(isPackage)) {
                    violations.Add(GetRepositoryRelativePath(project) + " -> " + GetRepositoryRelativePath(reached) + " references " + package);
                }
            }
            // A restored project lists every package it resolves, so a NuGet dependency that brings the package in shows up here.
            string assets = Path.Combine(Path.GetDirectoryName(project)!, "obj", "project.assets.json");
            if (!File.Exists(assets)) continue;
            using JsonDocument document = JsonDocument.Parse(File.ReadAllText(assets));
            if (!document.RootElement.TryGetProperty("libraries", out JsonElement libraries)) continue;
            foreach (JsonProperty library in libraries.EnumerateObject()) {
                string id = library.Name.Split('/')[0];
                if (isPackage(id) && library.Value.TryGetProperty("type", out JsonElement type) && type.GetString() == "package") {
                    violations.Add(GetRepositoryRelativePath(project) + " resolves " + library.Name);
                }
            }
        }

        Assert.True(violations.Count == 0, "Packable projects reach " + description + ":" + Environment.NewLine + string.Join(Environment.NewLine, violations.Distinct()));
    }

    private static bool IsOpenXmlSdkPackage(string id) =>
        id.Equals("DocumentFormat.OpenXml", StringComparison.OrdinalIgnoreCase) ||
        id.StartsWith("DocumentFormat.OpenXml.", StringComparison.OrdinalIgnoreCase);

    private static bool IsBuildOrWebsiteProject(string projectPath) {
        string relative = GetRepositoryRelativePath(projectPath);
        return relative.StartsWith("Build/", StringComparison.OrdinalIgnoreCase) || relative.StartsWith("Website/", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsPackable(string projectPath) {
        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;
        return !document.Descendants(ns + "IsPackable").Any(static element => string.Equals(element.Value.Trim(), "false", StringComparison.OrdinalIgnoreCase)) &&
            !document.Descendants(ns + "IsTestProject").Any(static element => string.Equals(element.Value.Trim(), "true", StringComparison.OrdinalIgnoreCase));
    }

    private static IEnumerable<string> ProjectClosure(string projectPath) {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var pending = new Stack<string>();
        pending.Push(Path.GetFullPath(projectPath));
        while (pending.Count > 0) {
            string current = pending.Pop();
            if (!seen.Add(current) || !File.Exists(current)) continue;
            yield return current;
            foreach (string reference in GetProjectReferences(current)) {
                pending.Push(Path.GetFullPath(Path.Combine(Path.GetDirectoryName(current)!, reference.Replace('/', Path.DirectorySeparatorChar))));
            }
        }
    }

    private static string GetRepositoryRoot([System.Runtime.CompilerServices.CallerFilePath] string sourcePath = "") =>
        OfficeIMO.Tests.RepositoryTestPaths.Find(sourcePath);

    private static string GetSourcePath(string projectRelativePath) => GetRepositoryPath("Sources/" + projectRelativePath);

    private static string GetRepositoryPath(string relativePath) {
        Assert.False(Path.IsPathRooted(relativePath), "Repository-relative path must not be rooted: " + relativePath);

        var repositoryRoot = Path.GetFullPath(GetRepositoryRoot());
        if (!repositoryRoot.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)) {
            repositoryRoot += Path.DirectorySeparatorChar;
        }

        var parts = NormalizeProjectPath(relativePath)
            .Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
        var combinedPath = repositoryRoot;
        foreach (var part in parts) {
            Assert.False(Path.IsPathRooted(part), "Repository-relative path segment must not be rooted: " + relativePath);
            combinedPath = AppendRepositoryPathSegment(combinedPath, part);
        }

        combinedPath = Path.GetFullPath(combinedPath);

        Assert.True(
            combinedPath.StartsWith(repositoryRoot, StringComparison.Ordinal),
            "Repository-relative path must stay under repository root: " + relativePath);
        return combinedPath;
    }

    private static string[] EnumerateProjectFiles() =>
        Directory.EnumerateFiles(GetRepositoryRoot(), "*.csproj", SearchOption.AllDirectories)
            .Where(static path => !path.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase))
            .Where(static path => !path.Contains($"{Path.DirectorySeparatorChar}obj{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase))
            .Where(static path => !path.Contains($"{Path.DirectorySeparatorChar}Ignore{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase))
            .Where(static path => new FileInfo(path).Length > 0)
            .ToArray();

    private static IEnumerable<string> EnumerateDocumentImageRenderingSourceFiles() {
        foreach (string relativeRoot in DocumentImageRenderingRoots) {
            string root = GetSourcePath(relativeRoot);
            if (!Directory.Exists(root)) {
                continue;
            }

            foreach (string sourceFile in Directory.EnumerateFiles(root, "*.cs", SearchOption.AllDirectories)) {
                if (sourceFile.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase) ||
                    sourceFile.Contains($"{Path.DirectorySeparatorChar}obj{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }

                yield return sourceFile;
            }
        }
    }

    private static bool ContainsForbiddenDocumentImageRenderingSourceTerm(string source, string forbiddenTerm) {
        if (string.Equals(forbiddenTerm, "soffice", StringComparison.OrdinalIgnoreCase)) {
            return Regex.IsMatch(source, @"(?<![A-Za-z0-9_])soffice(?:\.exe)?(?![A-Za-z0-9_])", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }

        return source.Contains(forbiddenTerm, StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsApprovedExternalCompatibilitySourceTerm(string relativePath, string forbiddenTerm) =>
        ApprovedExternalCompatibilitySourceTerms.TryGetValue(relativePath, out HashSet<string>? allowedTerms) &&
        allowedTerms.Contains(forbiddenTerm);

    private static IEnumerable<string> EnumerateDocumentImageRenderingProjectFiles() {
        foreach (string relativeRoot in DocumentImageRenderingRoots) {
            string projectPath = GetSourcePath(relativeRoot + "/" + relativeRoot + ".csproj");
            if (File.Exists(projectPath)) {
                yield return projectPath;
            }
        }
    }

    private static bool IsNonProductionProject(string projectPath) {
        string normalized = projectPath.Replace('\\', '/');
        return normalized.Contains("/OfficeIMO.Tests/", StringComparison.OrdinalIgnoreCase) ||
            normalized.Contains("/OfficeIMO.VerifyTests/", StringComparison.OrdinalIgnoreCase) ||
            normalized.Contains("/Build/ProducerCorpus/", StringComparison.OrdinalIgnoreCase) ||
            normalized.Contains(".Tests/", StringComparison.OrdinalIgnoreCase) ||
            normalized.Contains(".Benchmarks", StringComparison.OrdinalIgnoreCase) ||
            normalized.Contains("/OfficeIMO.Examples/", StringComparison.OrdinalIgnoreCase);
    }

    private static string AppendRepositoryPathSegment(string basePath, string segment) =>
        basePath.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? basePath + segment
            : basePath + Path.DirectorySeparatorChar + segment;

    private static string NormalizeProjectPath(string? path) =>
        (path ?? string.Empty).Replace('\\', '/');

    private static string GetRepositoryRelativePath(string path) {
        var repositoryRoot = Path.GetFullPath(GetRepositoryRoot());
        if (!repositoryRoot.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)) {
            repositoryRoot += Path.DirectorySeparatorChar;
        }

        var rootUri = new Uri(repositoryRoot, UriKind.Absolute);
        var pathUri = new Uri(Path.GetFullPath(path), UriKind.Absolute);
        var relativePath = Uri.UnescapeDataString(rootUri.MakeRelativeUri(pathUri).ToString());
        Assert.False(
            relativePath == ".." || relativePath.StartsWith("../", StringComparison.Ordinal),
            "Path must stay under repository root: " + path);
        return NormalizeProjectPath(relativePath);
    }

    private static string[] GetProjectReferences(string projectPath) {
        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        return document
            .Descendants(ns + "ProjectReference")
            .Select(static e => NormalizeProjectPath((string?)e.Attribute("Include")))
            .Where(static include => !string.IsNullOrWhiteSpace(include))
            .ToArray();
    }

    private static void AssertProjectReferences(string relativeProjectPath, params string[] expectedProjectNames) {
        string[] actual = GetProjectReferences(GetRepositoryPath(relativeProjectPath))
            .Select(static reference => Path.GetFileNameWithoutExtension(reference))
            .OrderBy(static name => name, StringComparer.OrdinalIgnoreCase)
            .ToArray();
        string[] expected = expectedProjectNames
            .OrderBy(static name => name, StringComparer.OrdinalIgnoreCase)
            .ToArray();

        Assert.Equal(expected, actual, StringComparer.OrdinalIgnoreCase);
    }

    // MSBuild defaults PackageId to the project name when the project does not set one.
    private static string ResolvePackageId(string projectPath) {
        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;
        string? packageId = document.Descendants(ns + "PackageId").Select(_ => _.Value).SingleOrDefault();
        if (!string.IsNullOrWhiteSpace(packageId)) {
            return packageId!;
        }

        return Path.GetFileNameWithoutExtension(projectPath);
    }

    private static string[] GetPackageReferences(string projectPath) {
        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        return document
            .Descendants(ns + "PackageReference")
            .Select(static e => (string?)e.Attribute("Include") ?? string.Empty)
            .Where(static include => !string.IsNullOrWhiteSpace(include))
            .ToArray();
    }

    private static IEnumerable<string> ProjectReferencesPackages(string projectPath, IReadOnlyCollection<string> packageIds) {
        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        return document
            .Descendants(ns + "PackageReference")
            .Select(static e => (string?)e.Attribute("Include") ?? string.Empty)
            .Where(include => packageIds.Contains(include, StringComparer.OrdinalIgnoreCase));
    }

    private static string? GetPackageReferenceVersion(string projectPath, string packageId) {
        var document = XDocument.Load(projectPath);
        var ns = document.Root?.Name.Namespace ?? XNamespace.None;

        return document
            .Descendants(ns + "PackageReference")
            .Where(element => string.Equals((string?)element.Attribute("Include"), packageId, StringComparison.OrdinalIgnoreCase))
            .Select(static element => (string?)element.Attribute("Version"))
            .SingleOrDefault();
    }

    private static bool ContainsBuildOutput(string path) =>
        path.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase) ||
        path.Contains($"{Path.DirectorySeparatorChar}obj{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase);
}
