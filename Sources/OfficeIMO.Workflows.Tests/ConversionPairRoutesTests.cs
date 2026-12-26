using System.IO.Compression;
using System.Text;
using OfficeIMO.AsciiDoc;
using OfficeIMO.AsciiDoc.Markdown;
using OfficeIMO.Excel;
using OfficeIMO.Html;
using OfficeIMO.OneNote;
using OfficeIMO.OneNote.Html;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;

namespace OfficeIMO.Workflows.Tests;

public sealed class ConversionPairRoutesTests {
    [Theory]
    [InlineData("asciidoc-markdown", ".adoc", ".md", "= Marker\n\nVisible *bold*.\n")]
    [InlineData("markdown-asciidoc", ".md", ".adoc", "# Marker\n\nVisible **bold**.\n")]
    [InlineData("latex-markdown", ".tex", ".md", "\\documentclass{article}\n\\begin{document}\n\\section{Marker}\nVisible.\n\\end{document}\n")]
    [InlineData("markdown-latex", ".md", ".tex", "# Marker\n\nVisible **bold**.\n")]
    [InlineData("rtf-markdown", ".rtf", ".md", "{\\rtf1\\ansi Marker\\par Visible}")]
    [InlineData("rtf-html", ".rtf", ".html", "{\\rtf1\\ansi Marker\\par Visible}")]
    public async Task TextPairRoutesPreserveVisibleContentInThePublishedArtifact(string route, string sourceExtension,
        string targetExtension, string text) {
        var (bytes, report) = await ConvertFileAsync(route, sourceExtension, Encoding.UTF8.GetBytes(text), targetExtension);
        Assert.Contains("Marker", Encoding.UTF8.GetString(bytes), StringComparison.Ordinal);
        Assert.DoesNotContain(report.Diagnostics, finding => finding.LossKind == OfficeConversionLossKind.Failure);
        Assert.NotNull(report.OutputPath);
    }

    [Theory]
    [InlineData("html-rtf", ".html", "<h1>Marker</h1><p>Visible <b>bold</b>.</p>")]
    [InlineData("markdown-rtf", ".md", "# Marker\n\nVisible **bold**.\n")]
    public async Task RtfTargetsRetainNativeOutputOptions(string route, string extension, string text) {
        var (bytes, _) = await ConvertFileAsync(route, extension, Encoding.UTF8.GetBytes(text), ".rtf",
            new OfficeWorkflowRouteOptions { RtfSave = new RtfSaveOptions { IncludeGenerator = false } });
        using var stream = new MemoryStream(bytes);
        using RtfDocument document = RtfDocument.Load(stream);
        Assert.Contains(document.Paragraphs, paragraph => paragraph.ToPlainText().Contains("Marker", StringComparison.Ordinal));
        Assert.DoesNotContain("\\generator", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("docx-odt", "odt-docx", ".docx", ".odt")]
    [InlineData("xlsx-ods", "ods-xlsx", ".xlsx", ".ods")]
    [InlineData("pptx-odp", "odp-pptx", ".pptx", ".odp")]
    public async Task OpenDocumentPairsWriteRealNativePackagesInBothDirections(string forward, string reverse,
        string sourceExtension, string targetExtension) {
        byte[] original = CreateOfficeDocument(sourceExtension);
        var (odf, _) = await ConvertFileAsync(forward, sourceExtension, original, targetExtension,
            new OfficeWorkflowRouteOptions { OpenDocumentSave = new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 } });
        string content = PackageXml(odf);
        Assert.Contains("Marker", content, StringComparison.Ordinal);
        Assert.Contains("version=\"1.3\"", content, StringComparison.Ordinal);
        var (office, _) = await ConvertFileAsync(reverse, targetExtension, odf, sourceExtension);
        Assert.Contains("Marker", PackageXml(office), StringComparison.Ordinal);

        using var packagedInput = new MemoryStream(odf);
        using OdfDocument flatModel = OdfDocument.Load(packagedInput);
        using var flat = new MemoryStream();
        flatModel.Save(flat, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
        var (officeFromFlat, _) = await ConvertFileAsync(reverse, ".f" + targetExtension.Substring(1), flat.ToArray(), sourceExtension);
        Assert.Contains("Marker", PackageXml(officeFromFlat), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ExcelHtmlRoutesPreserveEncryptedWorkbookContentInBothDirections() {
        using var source = new MemoryStream();
        using (ExcelDocument workbook = ExcelDocument.Create()) {
            workbook.AddSheet("Secure").Cell(1, 1).Value("Encrypted marker");
            workbook.Save(source, new ExcelSaveOptions { Password = "test-only-password" });
        }
        source.Position = 0;
        using var html = new MemoryStream();
        OfficeConversionReport exported = await OfficeConverter.ConvertAsync(source, OfficeDocumentFormat.Excel,
            html, OfficeDocumentFormat.Html, new OfficeConversionOptions { SourcePassword = "test-only-password" });
        Assert.Contains("Encrypted marker", Encoding.UTF8.GetString(html.ToArray()), StringComparison.Ordinal);
        Assert.DoesNotContain(exported.Diagnostics, finding => finding.LossKind == OfficeConversionLossKind.Failure);
        html.Position = 0;
        using var restored = new MemoryStream();
        await OfficeConverter.ConvertAsync(html, OfficeDocumentFormat.Html, restored, OfficeDocumentFormat.Excel);
        restored.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(restored);
        Assert.Equal("Secure", reopened.Sheets[0].Name);
        Assert.True(reopened.Sheets[0].TryGetCellText(1, 1, out string? value));
        Assert.Equal("Encrypted marker", value);
        Assert.True(source.CanRead);
        Assert.True(html.CanRead);
        Assert.True(restored.CanWrite);
    }

    [Fact]
    public async Task RoutesApplyTheOutputLimitOfTheirConversionOptions() {
        var settings = new OfficeWorkflowRouteOptions {
            RtfWord = new() { MaxOutputBytes = 1 }, WordOdt = new() { MaxOutputBytes = 1 }
        };
        await Assert.ThrowsAsync<OfficeConversionException>(() =>
            ConvertFileAsync("rtf-docx", ".rtf", Encoding.ASCII.GetBytes(@"{\rtf1\ansi Marker\par}"), ".docx", settings));
        await Assert.ThrowsAsync<OfficeConversionException>(() =>
            ConvertFileAsync("docx-odt", ".docx", CreateOfficeDocument(".docx"), ".odt", settings));
    }

    [Fact]
    public async Task WordRtfPairUsesNativeWordSaveAndRtfReadContracts() {
        var (rtf, _) = await ConvertFileAsync("docx-rtf", ".docx", CreateOfficeDocument(".docx"), ".rtf");
        var (word, _) = await ConvertFileAsync("rtf-docx", ".rtf", rtf, ".docx");
        using var stream = new MemoryStream(word);
        using WordDocument document = WordDocument.Load(stream);
        Assert.Contains(document.Paragraphs, paragraph => paragraph.Text.Contains("Marker", StringComparison.Ordinal));
    }

    [Fact]
    public async Task OneNoteRoutesPreserveSectionOptionsAndSemanticProjection() {
        var (one, _) = await ConvertFileAsync("html-onenote", ".html", Encoding.UTF8.GetBytes("<h1>Marker</h1><p>Visible notes.</p>"), ".one",
            new OfficeWorkflowRouteOptions { HtmlOneNote = new HtmlOneNoteExportOptions { SectionName = "Imported section" } });
        using var input = new MemoryStream(one);
        using OneNoteSection section = OneNoteSection.Load(input);
        Assert.Equal("Imported section", section.Name);
        foreach ((string route, string extension) in new[] { ("onenote-html", ".html"), ("onenote-markdown", ".md"), ("onenote-pdf", ".pdf") }) {
            var (output, _) = await ConvertFileAsync(route, ".one", one, extension);
            if (extension == ".pdf") {
                using PdfDocument pdf = PdfDocument.Load(output);
                Assert.Contains("Marker", pdf.ExtractText(), StringComparison.Ordinal);
            } else Assert.Contains("Marker", Encoding.UTF8.GetString(output), StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task NotebookProjectionIncludesNestedSectionsFromLocalTocAndPortablePackage(bool package) {
        string directory = Directory.CreateTempSubdirectory("officeimo-notebook-route-").FullName;
        try {
            OneNoteNotebook notebook = CreateNotebook();
            string source;
            if (package) {
                source = Path.Combine(directory, "notebook.onepkg");
                notebook.Save(source);
            } else {
                string folder = Path.Combine(directory, "Notebook");
                notebook.SaveToDirectory(folder);
                source = Path.Combine(folder, "Open Notebook.onetoc2");
            }
            string output = Path.Combine(directory, "target.md");
            OfficeConversionReport report = await OfficeConverter.ConvertAsync(source, output,
                new OfficeConversionOptions { RouteId = "onenote-markdown" });
            string text = await File.ReadAllTextAsync(output);
            Assert.Contains("Root marker", text, StringComparison.Ordinal);
            Assert.Contains("Nested marker", text, StringComparison.Ordinal);
            Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_TOC_STREAM_METADATA_ONLY");
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Fact]
    public async Task NotebookSectionChangeBeforePublicationKeepsTheExistingDestination() {
        string directory = Directory.CreateTempSubdirectory("officeimo-notebook-change-").FullName;
        try {
            string folder = Path.Combine(directory, "Notebook");
            CreateNotebook().SaveToDirectory(folder);
            string source = Path.Combine(folder, "Open Notebook.onetoc2");
            string section = Directory.EnumerateFiles(folder, "*.one").Single();
            string output = Path.Combine(directory, "target.md");
            await File.WriteAllTextAsync(output, "Keep existing destination");
            OfficeConversionException error = await Assert.ThrowsAsync<OfficeConversionException>(() => OfficeConverter.ConvertAsync(source, output,
                new OfficeConversionOptions { RouteId = "onenote-markdown", FileConflict = OfficeFileConflictPolicy.Replace,
                    PublicationGuard = new ChangingSectionGuard(section) }));
            Assert.True(error.Report.HasLoss);
            Assert.Equal("Keep existing destination", await File.ReadAllTextAsync(output));
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Fact]
    public async Task StrictPairLossRejectsBeforeWritingTheCallerStreamAndRetainsSourceDiagnostics() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes("---\n"));
        using var output = new MemoryStream();
        OfficeConversionException error = await Assert.ThrowsAsync<OfficeConversionException>(() =>
            OfficeConverter.ConvertAsync(source, OfficeDocumentFormat.Markdown, output, OfficeDocumentFormat.AsciiDoc,
                new OfficeConversionOptions { LossPolicy = OfficeLossPolicy.Fail, RouteOptions = new OfficeWorkflowRouteOptions {
                    MarkdownAsciiDoc = new MarkdownAsciiDocExportOptions { UnsupportedContent = OfficeIMO.OfficeUnsupportedContentMode.Omit }
                } }));
        Assert.True(error.Report.HasLoss);
        Assert.Contains(error.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Equal(0, output.Length);
        Assert.True(source.CanRead);
        Assert.True(output.CanWrite);
    }

    [Theory]
    [InlineData("docx-rtf", ".docx", ".rtf")]
    [InlineData("docx-odt", ".docx", ".odt")]
    [InlineData("xlsx-ods", ".xlsx", ".ods")]
    [InlineData("xlsx-html", ".xlsx", ".html")]
    [InlineData("pptx-odp", ".pptx", ".odp")]
    public async Task OfficePairRoutesRejectXmlBeyondTheConfiguredLimitBeforeWriting(string route, string sourceExtension,
        string targetExtension) {
        byte[] original = CreateOfficeDocument(sourceExtension);
        using var source = new MemoryStream(original);
        using var output = new MemoryStream();
        OfficeLimitExceededException error = await Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
            OfficeConverter.ConvertAsync(source, OfficeConverter.FormatForExtension(sourceExtension), output,
                OfficeConverter.FormatForExtension(targetExtension), new OfficeConversionOptions {
                    RouteId = route, SourceName = "source" + sourceExtension, TargetName = "output" + targetExtension,
                    MaxXmlCharactersInPart = 1
                }));
        Assert.Equal(nameof(OfficeConversionOptions.MaxXmlCharactersInPart), error.LimitName);
        Assert.Equal(0, output.Length);
        Assert.Equal(original, source.ToArray());
    }

    [Fact]
    public async Task WorkbookHtmlUsesTheSharedCultureUnlessItsOwnOptionsNameOne() {
        using var workbook = ExcelDocument.Create();
        workbook.AddSheet("Data").Cell(1, 1).Value(1234.5);
        var options = new OfficeConversionOptions {
            RouteId = "xlsx-html", SourceName = "source.xlsx", TargetName = "output.html", Culture = System.Globalization.CultureInfo.GetCultureInfo("de-DE")
        };
        Assert.Contains(">1234,5<", await Html(), StringComparison.Ordinal);
        options.RouteOptions = new OfficeWorkflowRouteOptions { ExcelHtml = new() { Culture = System.Globalization.CultureInfo.InvariantCulture } };
        Assert.Contains(">1234.5<", await Html(), StringComparison.Ordinal);

        async Task<string> Html() {
            using var source = new MemoryStream(workbook.ToBytes());
            using var output = new MemoryStream();
            await OfficeConverter.ConvertAsync(source, OfficeDocumentFormat.Excel, output, OfficeDocumentFormat.Html, options);
            return System.Text.Encoding.UTF8.GetString(output.ToArray());
        }
    }

    [Fact]
    public void RouteSnapshotsPreserveLossThresholdsWithoutSharingMutableLoadLimits() {
        var original = new OfficeWorkflowRouteOptions {
            WordOdt = new WordOdtExportOptions { LossPolicy = OfficeLossPolicy.Fail },
            RtfLoad = new RtfLoadOptions(),
            AsciiDocLoad = new AsciiDocLoadOptions { MaxTableCellCount = 11 }
        };
        OfficeWorkflowRouteOptions odf = original.ForRoute("docx-odt");
        Assert.Equal(OfficeLossPolicy.Fail, odf.WordOdt!.LossPolicy);
        original.WordOdt.LossPolicy = OfficeLossPolicy.Report;
        Assert.Equal(OfficeLossPolicy.Fail, odf.WordOdt.LossPolicy);
        OfficeWorkflowRouteOptions rtf = original.ForRoute("rtf-markdown");
        original.RtfLoad.Limits.MaxDepth = 3;
        Assert.NotEqual(3, rtf.RtfLoad!.Limits.MaxDepth);
        Assert.Null(rtf.WordOdt);
        OfficeWorkflowRouteOptions asciiDoc = original.ForRoute("asciidoc-markdown");
        original.AsciiDocLoad.MaxTableCellCount = 22;
        Assert.Equal(11, asciiDoc.AsciiDocLoad!.MaxTableCellCount);
    }

    [Theory]
    [InlineData(".rtf")]
    [InlineData(".one")]
    [InlineData(".xlsx")]
    public async Task HtmlPairRoutesWriteTheirExternalStylesheetBesideTheFile(string extension) {
        string directory = Directory.CreateTempSubdirectory("officeimo-pair-stylesheet-").FullName;
        try {
            string input = Path.Combine(directory, "source" + extension), output = Path.Combine(directory, "page.html");
            var settings = new OfficeWorkflowRouteOptions();
            if (extension == ".rtf") {
                await File.WriteAllTextAsync(input, "{\\rtf1\\ansi Styled\\par}");
                settings.RtfHtml = new RtfHtmlExportOptions();
                settings.RtfHtml.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.ExternalFile;
            } else if (extension == ".one") {
                using (var section = OneNoteSection.Create()) { section.AddPage(new OneNotePage { Title = "Styled" }); section.Save(input); }
                settings.OneNoteHtml = new OneNoteHtmlExportOptions();
                settings.OneNoteHtml.HtmlOptions.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.ExternalFile;
            } else {
                await File.WriteAllBytesAsync(input, CreateOfficeDocument(".xlsx"));
                settings.ExcelHtml = new OfficeIMO.Excel.Html.ExcelHtmlExportOptions();
                settings.ExcelHtml.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.ExternalFile;
            }

            await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions { RouteOptions = settings });

            Assert.Contains("href=\"page.css\"", await File.ReadAllTextAsync(output), StringComparison.Ordinal);
            Assert.True(File.Exists(Path.Combine(directory, "page.css")));
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Fact]
    public async Task RtfMarkdownSavesPicturesBesideTheMarkdownFile() {
        byte[] png = OfficeIMO.Drawing.OfficePngWriter.Encode(new OfficeIMO.Drawing.OfficeRasterImage(20, 10, OfficeColor.Red));
        byte[] rtf = Encoding.ASCII.GetBytes(@"{\rtf1\ansi Marker {\pict\pngblip\picwgoal300\pichgoal150 " + Convert.ToHexString(png) + @"}{\pict\dibitmap0 " + Convert.ToHexString(PaletteBitmap()) + @"}\par}");
        string directory = Directory.CreateTempSubdirectory("officeimo-rtf-pictures-").FullName;
        try {
            string input = Path.Combine(directory, "source.rtf"), output = Path.Combine(directory, "my notes.md");
            await File.WriteAllBytesAsync(input, rtf);
            await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions { RouteId = "rtf-markdown", LossPolicy = OfficeLossPolicy.Fail });
            Assert.Contains("](my%20notes-image-1.png)", await File.ReadAllTextAsync(output), StringComparison.Ordinal);
            Assert.Equal(png, await File.ReadAllBytesAsync(Path.Combine(directory, "my notes-image-1.png")));
            // RTF leaves out the file header of a bitmap: the pixels start behind it, the 40-byte header and two colors.
            byte[] bitmap = await File.ReadAllBytesAsync(Path.Combine(directory, "my notes-image-2.bmp"));
            Assert.Equal("BM", Encoding.ASCII.GetString(bitmap, 0, 2));
            Assert.Equal(14 + 40 + 8, BitConverter.ToInt32(bitmap, 10));

            // A renamed Markdown file must not replace the pictures of the first one.
            OfficeConversionReport renamed = await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions {
                RouteId = "rtf-markdown", FileConflict = OfficeFileConflictPolicy.Rename
            });
            Assert.Contains("](data:image/png;base64,", await File.ReadAllTextAsync(renamed.OutputPath!), StringComparison.Ordinal);
            Assert.Equal(5, Directory.GetFiles(directory).Length);
        } finally { Directory.Delete(directory, recursive: true); }

        // An 8 x 1 bitmap with one bit per pixel.
        static byte[] PaletteBitmap() {
            var bytes = new byte[40 + 8 + 4];
            bytes[0] = 40; bytes[4] = 8; bytes[8] = 1; bytes[12] = 1; bytes[14] = 1;
            bytes[44] = bytes[45] = bytes[46] = 255; bytes[48] = 0xAA;
            return bytes;
        }
    }

    private static async Task<(byte[] Bytes, OfficeConversionReport Report)> ConvertFileAsync(string route, string sourceExtension,
        byte[] source, string targetExtension, OfficeWorkflowRouteOptions? settings = null) {
        string directory = Directory.CreateTempSubdirectory("officeimo-pair-route-").FullName;
        try {
            string input = Path.Combine(directory, "source" + sourceExtension), output = Path.Combine(directory, "target" + targetExtension);
            await File.WriteAllBytesAsync(input, source);
            OfficeConversionReport report = await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions {
                RouteId = route, RouteOptions = settings
            });
            Assert.Equal(source, await File.ReadAllBytesAsync(input));
            return (await File.ReadAllBytesAsync(output), report);
        } finally { Directory.Delete(directory, recursive: true); }
    }

    private static byte[] CreateOfficeDocument(string extension) {
        using var output = new MemoryStream();
        switch (extension) {
            case ".docx":
                using (WordDocument document = WordDocument.Create()) { document.AddParagraph("Marker"); document.Save(output); }
                break;
            case ".xlsx":
                using (ExcelDocument document = ExcelDocument.Create()) { document.AddSheet("Data").Cell(1, 1).Value("Marker"); document.Save(output); }
                break;
            case ".pptx":
                using (PowerPointDocument document = PowerPointDocument.Create()) { document.AddSlide().AddTextBox("Marker"); document.Save(output); }
                break;
        }
        return output.ToArray();
    }

    private static OneNoteNotebook CreateNotebook() {
        var notebook = OneNoteNotebook.Create();
        notebook.Name = "Notebook";
        var section = OneNoteSection.Create();
        section.Name = "Root";
        section.AddPage(new OneNotePage { Title = "Root marker" });
        notebook.AddSection(section);
        var group = new OneNoteSectionGroup { Name = "Group" };
        var nested = OneNoteSection.Create();
        nested.Name = "Nested";
        nested.AddPage(new OneNotePage { Title = "Nested marker" });
        group.AddSection(nested);
        notebook.AddSectionGroup(group);
        return notebook;
    }

    private sealed class ChangingSectionGuard(string path) : IOfficePublicationGuard {
        public async Task<bool> CanPublishAsync(string destination, bool isDirectory, CancellationToken token) {
            await File.AppendAllTextAsync(path, "changed", token);
            return true;
        }
    }

    private static string PackageXml(byte[] bytes) {
        using var stream = new MemoryStream(bytes);
        using var package = new ZipArchive(stream, ZipArchiveMode.Read);
        return string.Join("\n", package.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal))
            .Select(entry => { using var input = entry.Open(); using var reader = new StreamReader(input); return reader.ReadToEnd(); }));
    }
}
