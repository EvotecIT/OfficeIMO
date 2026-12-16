#if NET8_0_OR_GREATER
using System.Text;
using System.Text.Json;
using System.IO.Compression;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Mhtml;
using OfficeIMO.Tool.Commands.Html;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class HtmlCommandTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HtmlTool_DefaultPageImagesMatchItsPdfPages(bool explicitUnicodeFont) {
        string? fontPath = explicitUnicodeFont ? Path.GetTempFileName() : null;
        string[] fontArguments = Array.Empty<string>();
        if (fontPath != null) {
            File.WriteAllBytes(fontPath, OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(
                "First łSecond0123456789 /".Distinct().Select(character => (int)character).ToArray()));
            fontArguments = new[] { "--font-family", "Tool Unicode", "--font-regular", fontPath };
        }
        try {
            string html = "<style>@page{size:144px 96px;margin:8px;"
                + "@bottom-center{content:counter(page) ' / ' counter(pages)}}"
                + "body{margin:0;font:12px Arial}</style><p>First</p><p style='break-before:page'>Second</p>";
            if (explicitUnicodeFont) html = html.Replace("First", "First ł", StringComparison.Ordinal);
            await using var imageInput = new MemoryStream(Encoding.UTF8.GetBytes(html));
            await using var imageOutput = new MemoryStream();
            using var imageErrors = new StringWriter();
            int imageExit = await HtmlCommand.RunAsync(new[] {
                "render", "-", "--input-format", "html", "--output", "-"
            }.Concat(fontArguments).ToArray(), imageInput, imageOutput, imageErrors);
            Assert.True(imageExit == 0, imageErrors.ToString());

            await using var pdfInput = new MemoryStream(Encoding.UTF8.GetBytes(html));
            await using var pdfOutput = new MemoryStream();
            using var pdfErrors = new StringWriter();
            int pdfExit = await HtmlCommand.RunAsync(new[] {
                "convert", "-", "--input-format", "html", "--output", "-"
            }.Concat(fontArguments).ToArray(), pdfInput, pdfOutput, pdfErrors);
            Assert.True(pdfExit == 0, pdfErrors.ToString());
            var pdf = OfficeIMO.Pdf.PdfReadDocument.Open(pdfOutput.ToArray());
            using var pdfDocument = OfficeIMO.Pdf.PdfDocument.Load(pdfOutput.ToArray());
            var expected = OfficeIMO.Pdf.PdfImageExportExtensions.ToImages(pdfDocument, new OfficeIMO.Pdf.PdfImageExportOptions());
            Assert.Equal(2, expected.Count);
            Assert.Contains(explicitUnicodeFont ? "First ł" : "First", pdf.ExtractText(), StringComparison.Ordinal);
            using var archive = new ZipArchive(new MemoryStream(imageOutput.ToArray()), ZipArchiveMode.Read);
            for (int index = 0; index < expected.Count; index++) {
                using Stream page = archive.GetEntry($"pages/page-{index + 1:D4}.png")!.Open();
                using var bytes = new MemoryStream();
                page.CopyTo(bytes);
                Assert.Equal(expected[index].Bytes, bytes.ToArray());
            }
            using Stream manifestStream = archive.GetEntry("manifest.json")!.Open();
            using JsonDocument manifest = await JsonDocument.ParseAsync(manifestStream);
            Assert.Equal("print-paged-v1", manifest.RootElement.GetProperty("request").GetProperty("profileId").GetString());
        } finally {
            if (fontPath != null) File.Delete(fontPath);
        }
    }

    [Theory]
    [InlineData("convert", false, "html")]
    [InlineData("render", false, "html")]
    [InlineData("convert", true, "html")]
    [InlineData("render", true, "html")]
    [InlineData("convert", false, "mhtml")]
    [InlineData("render", false, "mhtml")]
    [InlineData("convert", false, "site-bundle")]
    [InlineData("render", false, "site-bundle")]
    public async Task HtmlTool_PreservesUntrustedComplexityLimitsWhenSettingInputByteLimit(string command, bool stylesheet, string format) {
        string html = stylesheet
            ? "<style>" + string.Concat(Enumerable.Repeat("p{color:red}", 10_001)) + "</style><p>Bounded input</p>"
            : string.Concat(Enumerable.Repeat("<div>", 300)) + "Deep input" + string.Concat(Enumerable.Repeat("</div>", 300));
        byte[] source = Encoding.UTF8.GetBytes(html);
        if (format == "mhtml") {
            source = Encoding.UTF8.GetBytes("MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=bounded\r\n\r\n"
                + "--bounded\r\nContent-Type: text/html; charset=utf-8\r\nContent-Location: https://example.test/index.html\r\n\r\n"
                + html + "\r\n--bounded--\r\n");
        } else if (format == "site-bundle") {
            using var bundle = new MemoryStream();
            using (var archive = new ZipArchive(bundle, ZipArchiveMode.Create, leaveOpen: true)) {
                using Stream entry = archive.CreateEntry("index.html").Open();
                await entry.WriteAsync(source);
            }
            source = bundle.ToArray();
        }
        await using var input = new MemoryStream(source);
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] { command, "-", "--input-format", format, "--output", "-", "--max-input-bytes", "1048576" },
            input, output, error);

        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exitCode);
        Assert.Contains("OfficeLimitExceededException", error.ToString(), StringComparison.Ordinal);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task HtmlTool_RendersStandardInputToDeterministicSvgArchive() {
        const string html = "<html><body><h1>Archive</h1><p>Retained pages</p></body></html>";
        await using var input = new MemoryStream(Encoding.UTF8.GetBytes(html));
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] {
                "render", "-", "--input-format", "html", "--output", "-",
                "--profile", "screen-full-page", "--encoder", "svg", "--pages", "all",
                "--viewport-width", "320", "--scale", "1.25"
            },
            input,
            output,
            error);

        Assert.True(exitCode == 0, error.ToString());
        using var archive = new ZipArchive(new MemoryStream(output.ToArray()), ZipArchiveMode.Read);
        Assert.Equal(new[] { "pages/page-0001.svg", "manifest.json" },
            archive.Entries.Select(entry => entry.FullName).ToArray());
        using Stream manifestStream = archive.GetEntry("manifest.json")!.Open();
        using JsonDocument manifest = await JsonDocument.ParseAsync(manifestStream);
        Assert.Equal("screen-full-page-v1",
            manifest.RootElement.GetProperty("request").GetProperty("profileId").GetString());
        Assert.Equal("Svg", manifest.RootElement.GetProperty("request").GetProperty("encoder").GetString());
        Assert.Equal(1.25D, manifest.RootElement.GetProperty("request").GetProperty("requestedScale").GetDouble());
    }

    [Fact]
    public async Task HtmlTool_RendersMhtmlWithEmbeddedResourcesToPageArchive() {
        var mhtml = MhtmlDocument.Create("<html><head><link rel='stylesheet' href='cid:style'></head><body><p>Bundled</p></body></html>", new MhtmlCreateOptions { Resources = new[] {
                new MhtmlResource(Encoding.UTF8.GetBytes("p{color:#336699}"), "text/css",
                    contentId: "style", fileName: "style.css")
            } });
        await using var input = new MemoryStream(mhtml.ToBytes());
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] {
                "render", "-", "--input-format", "mhtml", "--output", "-",
                "--profile", "screen-viewport", "--encoder", "svg"
            },
            input,
            output,
            error);

        Assert.True(exitCode == 0, error.ToString());
        using var archive = new ZipArchive(new MemoryStream(output.ToArray()), ZipArchiveMode.Read);
        using var svgReader = new StreamReader(archive.GetEntry("pages/page-0001.svg")!.Open(), Encoding.UTF8);
        string svg = await svgReader.ReadToEndAsync();
        Assert.Contains("Bundled", svg, StringComparison.Ordinal);
        Assert.Contains("#336699", svg, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(HtmlRenderDiagnosticCodes.ResourceUnavailable, error.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task HtmlTool_RetainsMhtmlDiagnosticsInStderrAndArchiveManifest() {
        var mhtml = MhtmlDocument.Create("<html><body><p>Duplicate resource evidence</p></body></html>", new MhtmlCreateOptions { Resources = new[] {
                new MhtmlResource(Encoding.UTF8.GetBytes("first"), "text/plain",
                    contentId: "duplicate", fileName: "first.txt"),
                new MhtmlResource(Encoding.UTF8.GetBytes("second"), "text/plain",
                    contentId: "duplicate", fileName: "second.txt")
            } });
        await using var input = new MemoryStream(mhtml.ToBytes());
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] { "render", "-", "--input-format", "mhtml", "--output", "-", "--encoder", "svg" },
            input,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
        Assert.Contains(MhtmlDiagnosticCodes.DuplicateContentId, error.ToString(), StringComparison.Ordinal);
        using var archive = new ZipArchive(new MemoryStream(output.ToArray()), ZipArchiveMode.Read);
        using Stream manifestStream = archive.GetEntry("manifest.json")!.Open();
        using JsonDocument manifest = await JsonDocument.ParseAsync(manifestStream);
        JsonElement diagnostic = Assert.Single(manifest.RootElement.GetProperty("diagnostics").EnumerateArray(),
            item => item.GetProperty("code").GetString() == MhtmlDiagnosticCodes.DuplicateContentId);
        Assert.Equal("OfficeIMO.Mhtml", diagnostic.GetProperty("component").GetString());
        Assert.Equal("html:input", diagnostic.GetProperty("provenance").GetProperty("targetAddress").GetString());
        Assert.True(manifest.RootElement.GetProperty("hasLoss").GetBoolean());
    }

    [Fact]
    public async Task HtmlTool_ConvertsStandardInputToPdfStandardOutput() {
        await using var input = new MemoryStream(Encoding.UTF8.GetBytes(
            "<html lang='en'><head><title>Tool</title></head><body><h1>Command line</h1><p>Ready</p></body></html>"));
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] { "convert", "-", "--input-format", "html", "--output", "-" },
            input,
            output,
            error);

        Assert.True(exitCode == 0, error.ToString());
        Assert.True(output.Length > 4);
        Assert.Equal("%PDF", Encoding.ASCII.GetString(output.ToArray(), 0, 4));
        Assert.Contains("Command line", OfficeIMO.Pdf.PdfReadDocument.Open(output.ToArray()).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task HtmlTool_ConvertsMhtmlStandardInputWithEmbeddedResources() {
        var archive = MhtmlDocument.Create("<html lang='en'><head><title>Archive</title><link rel='stylesheet' href='cid:style'></head><body><h1>MHTML command line</h1><p>resource</p></body></html>", new MhtmlCreateOptions { Resources = new[] {
                new MhtmlResource(
                    Encoding.UTF8.GetBytes("p::before{content:'Embedded '}"),
                    "text/css",
                    contentId: "style",
                    fileName: "style.css")
            } });
        await using var input = new MemoryStream(archive.ToBytes());
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] { "convert", "-", "--input-format", "mhtml", "--output", "-" },
            input,
            output,
            error);

        Assert.True(exitCode == 0, error.ToString());
        byte[] pdf = output.ToArray();
        Assert.Equal("%PDF", Encoding.ASCII.GetString(pdf, 0, 4));
        Assert.Contains("MHTML command line", OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Embedded resource", OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.DoesNotContain("StylesheetResourceUnavailable", error.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task HtmlTool_EmitsMachineReadableCapabilityContract() {
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] { "capabilities", "--format", "json" },
            input,
            output,
            error);

        Assert.Equal(0, exitCode);
        using JsonDocument json = JsonDocument.Parse(output.ToArray());
        Assert.Equal(JsonValueKind.Object, json.RootElement.ValueKind);
        Assert.Equal(3, json.RootElement.GetProperty("schemaVersion").GetInt32());
        Assert.Contains(json.RootElement.GetProperty("profiles").EnumerateArray(), item =>
            item.GetProperty("id").GetString() == HtmlCapabilityProfileIds.StaticScreenV1
            && item.GetProperty("promotion").GetString() == "StableDefault");
        Assert.Contains(json.RootElement.GetProperty("renderProfiles").EnumerateArray(), item =>
            item.GetProperty("id").GetString() == "screen-snapshot-paged-v1"
            && item.GetProperty("cssMedia").GetString() == "Screen"
            && item.GetProperty("pagination").GetString() == "FixedCanvasSlicing"
            && item.GetProperty("coverage").GetString() == "Qualified"
            && item.GetProperty("promotion").GetString() == "QualifiedOptIn");
        Assert.Contains(json.RootElement.GetProperty("capabilities").EnumerateArray(), item =>
            item.GetProperty("id").GetString() == "css-length-math"
            && item.GetProperty("stages").EnumerateArray().Any(stage => stage.GetString() == "Layout")
            && item.GetProperty("profileBindings").EnumerateArray().Any(binding =>
                binding.GetProperty("profileId").GetString() == HtmlCapabilityProfileIds.StaticScreenV1
                && binding.GetProperty("coverage").GetString() == "Qualified"
                && binding.GetProperty("handling").GetString() == "Native"));
    }

    [Fact]
    public async Task HtmlTool_AcceptsTheExplicitTextCapabilityFormat() {
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] { "capabilities", "--format", "text" },
            input,
            output,
            error);

        Assert.Equal(0, exitCode);
        string text = Encoding.UTF8.GetString(output.ToArray());
        Assert.Contains("schemaVersion\t3", text, StringComparison.Ordinal);
        Assert.Contains("profile\tstatic-screen-v1\t1.0\tStableDefault", text, StringComparison.Ordinal);
        Assert.Contains("renderProfile\tprint-paged-v1\tPrint\tPaged\tFragmentedReflow\tSeparate\tQualified\tStableDefault", text, StringComparison.Ordinal);
        Assert.Contains("capability\tcss-length-math\tCss\tCascadeAndCompute, Layout\tstatic-screen-v1\tQualified\tNative", text, StringComparison.Ordinal);
        Assert.Equal(string.Empty, error.ToString());
    }

    [Fact]
    public async Task HtmlTool_PdfUaStatusIsBoundToTheExactBytesWrittenToStandardOutput() {
        string fontPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".ttf");
        await File.WriteAllBytesAsync(
            fontPath,
            OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont(
                "Accessible tool outputProofExact artifact".Distinct().Select(static character => (int)character).ToArray()));
        await using var input = new MemoryStream(Encoding.UTF8.GetBytes(
            "<html lang='fr'><head><title>Accessible tool output</title></head><body><h1>Proof</h1><p>Exact artifact</p></body></html>"));
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        try {
            int exitCode = await HtmlCommand.RunAsync(
                new[] {
                    "convert", "-", "--input-format", "html", "--output", "-",
                    "--pdf-ua-language", "en-US",
                    "--font-family", "Tool Contract",
                    "--font-regular", fontPath
                },
                input,
                output,
                error);

            Assert.Equal(0, exitCode);
            byte[] artifact = output.ToArray();
            Assert.Equal("en-US", OfficeIMO.Pdf.PdfReadDocument.Open(artifact).CatalogLanguage);
            OfficeIMO.Pdf.PdfComplianceProofReport proof = OfficeIMO.Pdf.PdfDocument.Load(artifact)
                .AssessComplianceProof(OfficeIMO.Pdf.PdfComplianceProfile.PdfUa1);
            Assert.True(proof.HasArtifactEvidence);
            Assert.Equal(artifact.LongLength, proof.ArtifactSizeBytes);
            Assert.Contains("MissingExternalValidation", error.ToString(), StringComparison.Ordinal);
            Assert.DoesNotContain("MissingArtifactEvidence", error.ToString(), StringComparison.Ordinal);
            Assert.DoesNotContain("InternalGaps", error.ToString(), StringComparison.Ordinal);
        } finally {
            File.Delete(fontPath);
        }
    }

    [Fact]
    public void HtmlTool_RegistersExplicitFacesForLayoutAndPdfPainting() {
        byte[] regular = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont([65, 66, 32]);
        byte[] bold = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont([65, 66, 32]);
        byte[] italic = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont([65, 66, 32]);
        byte[] boldItalic = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont([65, 66, 32]);
        var options = new HtmlPdfExportOptions();

        HtmlCommand.ConfigureFontFamily(
            options,
            "Tool Layout Contract",
            regular,
            bold,
            italic,
            boldItalic);

        Assert.Equal("Tool Layout Contract", options.DefaultFontFamily);
        Assert.Equal(4, options.Fonts.Faces.Count);
        Assert.Equal(
            [OfficeFontStyle.Regular, OfficeFontStyle.Bold, OfficeFontStyle.Italic, OfficeFontStyle.Bold | OfficeFontStyle.Italic],
            options.Fonts.Faces.Select(face => face.Style).ToArray());
        Assert.True(options.Fonts.TryMeasureText(
            "AB",
            16D,
            options.DefaultFontFamily,
            OfficeFontStyle.Regular,
            out double width));
        Assert.True(width > 0D);
        Assert.Equal("Tool Layout Contract", options.PdfOptions.FontFamily);
    }

    [Fact]
    public async Task HtmlTool_RequiresAnExplicitFormatForStandardInput() {
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(
            new[] { "convert", "-", "--output", "-" },
            input,
            output,
            error);

        Assert.Equal(2, exitCode);
        Assert.Contains("--input-format", error.ToString(), StringComparison.Ordinal);
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData("convert", "input.html", "--format", "json")]
    [InlineData("capabilities", "--input-format", "html")]
    [InlineData("render", "input.html", "--pdf-ua-language", "en-US")]
    [InlineData("convert", "input.html", "--encoder", "svg")]
    [InlineData("convert", "input.html", "--profile", "continuous-vector")]
    public async Task HtmlTool_RejectsOptionsOwnedByAnotherSubcommand(params string[] arguments) {
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        int exitCode = await HtmlCommand.RunAsync(arguments, input, output, error);

        Assert.Equal(2, exitCode);
        Assert.Contains("command", error.ToString(), StringComparison.OrdinalIgnoreCase);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task HtmlTool_RejectsOutputSymlinkThatTargetsTheInputEvenWithForce() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-html-tool-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string inputPath = Path.Combine(directory, "source.html");
        string outputPath = Path.Combine(directory, "alias.pdf");
        const string source = "<html><body><p>Keep the source</p></body></html>";
        await File.WriteAllTextAsync(inputPath, source);
        File.CreateSymbolicLink(outputPath, inputPath);
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        try {
            int exitCode = await HtmlCommand.RunAsync(
                new[] { "convert", inputPath, "--output", outputPath, "--force" },
                input,
                output,
                error);

            Assert.Equal((int)OfficeImoToolExitCode.Usage, exitCode);
            Assert.Contains("different", error.ToString(), StringComparison.OrdinalIgnoreCase);
            Assert.Equal(source, await File.ReadAllTextAsync(inputPath));
        } finally {
            if (File.Exists(outputPath)) File.Delete(outputPath);
            if (File.Exists(inputPath)) File.Delete(inputPath);
            Directory.Delete(directory);
        }
    }

    [Fact]
    public async Task HtmlTool_RejectsOutputSymlinkThatTargetsAStylesheetEvenWithForce() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-html-tool-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string inputPath = Path.Combine(directory, "source.html");
        string stylesheetPath = Path.Combine(directory, "source.css");
        string outputPath = Path.Combine(directory, "alias.zip");
        const string stylesheet = "body{color:#336699}";
        await File.WriteAllTextAsync(inputPath, "<html><body><p>Keep the stylesheet</p></body></html>");
        await File.WriteAllTextAsync(stylesheetPath, stylesheet);
        File.CreateSymbolicLink(outputPath, stylesheetPath);
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        try {
            int exitCode = await HtmlCommand.RunAsync(
                new[] { "render", inputPath, "--stylesheet", stylesheetPath, "--output", outputPath, "--force" },
                input,
                output,
                error);

            Assert.Equal((int)OfficeImoToolExitCode.Usage, exitCode);
            Assert.Contains("stylesheet and font", error.ToString(), StringComparison.OrdinalIgnoreCase);
            Assert.Equal(stylesheet, await File.ReadAllTextAsync(stylesheetPath));
        } finally {
            if (File.Exists(outputPath)) File.Delete(outputPath);
            if (File.Exists(stylesheetPath)) File.Delete(stylesheetPath);
            if (File.Exists(inputPath)) File.Delete(inputPath);
            Directory.Delete(directory);
        }
    }

    [Fact]
    public async Task HtmlTool_ClassifiesDestinationIoFailuresAsOutputFailures() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-html-tool-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string inputPath = Path.Combine(directory, "source.html");
        string outputPath = Path.Combine(directory, "destination");
        await File.WriteAllTextAsync(inputPath, "<html><body><p>Output contract</p></body></html>");
        Directory.CreateDirectory(outputPath);
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();

        try {
            int exitCode = await HtmlCommand.RunAsync(
                new[] { "convert", inputPath, "--output", outputPath, "--force" },
                input,
                output,
                error);

            Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
            Assert.Contains("Output failed", error.ToString(), StringComparison.Ordinal);
        } finally {
            Directory.Delete(outputPath);
            File.Delete(inputPath);
            Directory.Delete(directory);
        }
    }
}
#endif
