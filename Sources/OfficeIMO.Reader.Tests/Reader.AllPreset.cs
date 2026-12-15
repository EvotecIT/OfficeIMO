using OfficeIMO.OneNote;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Archives;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderAllPresetTests {
    private static readonly string[] ExpectedModularHandlerIds = {
        "officeimo.reader.access",
        "officeimo.reader.archives",
        "officeimo.reader.asciidoc",
        "officeimo.reader.calendar",
        "officeimo.reader.cb7",
        "officeimo.reader.cbr",
        "officeimo.reader.cbt",
        "officeimo.reader.cbz",
        "officeimo.reader.chm",
        "officeimo.reader.csv",
        "officeimo.reader.dbf",
        "officeimo.reader.djvu",
        "officeimo.reader.docbook",
        "officeimo.reader.email",
        "officeimo.reader.email.address-book",
        "officeimo.reader.email.mailbox",
        "officeimo.reader.email.store",
        "officeimo.reader.epub",
        "officeimo.reader.excel",
        "officeimo.reader.excel.legacy",
        "officeimo.reader.fb2",
        "officeimo.reader.html",
        "officeimo.reader.image",
        "officeimo.reader.iwork",
        "officeimo.reader.json",
        "officeimo.reader.latex",
        "officeimo.reader.markdown",
        "officeimo.reader.mhtml",
        "officeimo.reader.mobi",
        "officeimo.reader.mobi-prc",
        "officeimo.reader.notebook",
        "officeimo.reader.onenote",
        "officeimo.reader.opendocument",
        "officeimo.reader.opml",
        "officeimo.reader.palmdoc",
        "officeimo.reader.pdf",
        "officeimo.reader.powerpoint",
        "officeimo.reader.powerpoint.binary",
        "officeimo.reader.project",
        "officeimo.reader.publisher",
        "officeimo.reader.rtf",
        "officeimo.reader.source-code",
        "officeimo.reader.subtitles",
        "officeimo.reader.text",
        "officeimo.reader.toml",
        "officeimo.reader.unknown",
        "officeimo.reader.vcard",
        "officeimo.reader.visio",
        "officeimo.reader.word",
        "officeimo.reader.word.legacy",
        "officeimo.reader.xml",
        "officeimo.reader.xps",
        "officeimo.reader.yaml"
    };

    [Fact]
    public void PresetRegistersEveryLocalAdapterAndExcludesProviders() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers()
            .Build();

        ReaderHandlerCapability[] modular = reader.Capabilities
            .Where(capability => capability.Origin == ReaderHandlerOrigin.OfficeIMO)
            .ToArray();

        Assert.Equal(ExpectedModularHandlerIds, modular.Select(capability => capability.Id).ToArray());
        ReaderHandlerCapability oneNote = Assert.Single(
            modular,
            capability => capability.Id == "officeimo.reader.onenote");
        Assert.Equal(
            new[] { ".one", ".onepkg", ".onetoc2" },
            oneNote.Extensions.OrderBy(extension => extension, StringComparer.Ordinal).ToArray());
        Assert.DoesNotContain(modular, capability => capability.Id.Contains("ocr", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(modular, capability => capability.Id.Contains("provider", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void PresetReadsBothXpsDialectsThroughTheirNativeAdapter() {
        var reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
        foreach (var format in new[] { OfficeIMO.Xps.XpsFormat.Xps, OfficeIMO.Xps.XpsFormat.OpenXps }) {
            var document = OfficeIMO.Xps.XpsDocument.Create(new OfficeIMO.Xps.XpsCreateOptions { Format = format });
            var page = document.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(200), global::OfficeIMO.OfficeLength.Pixels(100)));
            var markup = page.GetMarkup();
            markup.Add(new System.Xml.Linq.XElement(markup.Name.Namespace + "Glyphs",
                new System.Xml.Linq.XAttribute("UnicodeString", "Native preset text")));
            page.ReplaceMarkup(markup);
            var result = reader.ReadDocument(document.ToBytes(), "input" + (format == OfficeIMO.Xps.XpsFormat.Xps ? ".xps" : ".oxps"));
            Assert.Equal(ReaderInputKind.Xps, result.Kind);
            Assert.Equal("Native preset text", Assert.Single(result.Chunks).Text);
            Assert.Equal(OfficeDocumentPageProvenance.Native, result.GetPageProvenance());
        }
    }

    [Fact]
    public void PresetReadsOneNoteSectionNotebookAndPackage() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers()
            .Build();

        OfficeDocumentReadResult sectionResult = reader.ReadDocument(
            Path.Combine(AppContext.BaseDirectory, "OneNoteFixtures", "testOneNote2016.one"));
        AssertOneNotePresetResult(sectionResult);

        OneNoteNotebook notebook = CreateOneNoteNotebook();
        using (var package = new MemoryStream(OneNotePackageWriter.Write(notebook))) {
            OfficeDocumentReadResult packageResult = reader.ReadDocument(package, "preset.onepkg");
            AssertOneNotePresetResult(packageResult);
        }
        // A OneNote package is a Cabinet file, so the archive handler's .cab registration must not claim it.
        byte[] cabinetNotebook = OneNotePackageWriter.Write(notebook);
        foreach (ReaderDetectionMode mode in new[] { ReaderDetectionMode.ContentWhenUnknown, ReaderDetectionMode.PreferContent }) {
            AssertOneNotePresetResult(reader.ReadDocument(new MemoryStream(cabinetNotebook), "preset.cab", new ReaderOptions { DetectionMode = mode }));
        }

        string root = Path.Combine(Path.GetTempPath(), "OfficeIMO-Reader-All-OneNote-" + Guid.NewGuid().ToString("N"));
        try {
            OneNoteNotebookWriter.Write(notebook, root);
            OfficeDocumentReadResult notebookResult = reader.ReadDocument(
                Path.Combine(root, "Open Notebook.onetoc2"));
            Assert.Equal(ReaderInputKind.OneNote, notebookResult.Kind);
            Assert.Contains("officeimo.reader.onenote", notebookResult.CapabilitiesUsed);
            Assert.DoesNotContain(notebookResult.Chunks, chunk =>
                chunk.Text.Contains("Reader All OneNote content", StringComparison.Ordinal));

            OfficeDocumentReader siblingEnabled = new OfficeDocumentReaderBuilder()
                .AddAllOfficeIMOHandlers(new ReaderAllOptions {
                    OneNote = new OfficeIMO.Reader.OneNote.ReaderOneNoteOptions {
                        AllowTableOfContentsSiblingFileReads = true
                    }
                })
                .Build();
            OfficeDocumentReadResult optedInResult = siblingEnabled.ReadDocument(
                Path.Combine(root, "Open Notebook.onetoc2"));
            AssertOneNotePresetResult(optedInResult);
            Assert.Contains(optedInResult.Chunks, chunk =>
                chunk.Text.Contains("Reader All OneNote content", StringComparison.Ordinal));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, true);
        }
    }

    [Fact]
    public void PresetConfigurationRemainsInstanceScoped() {
        OfficeDocumentReader configured = new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers(new ReaderAllOptions {
                Csv = new Csv.ReaderCsvOptions { ChunkRows = 1 }
            })
            .Build();
        OfficeDocumentReader unconfigured = new OfficeDocumentReaderBuilder().Build();

        Assert.Contains(configured.Capabilities, capability => capability.Id == "officeimo.reader.csv" && capability.Origin == ReaderHandlerOrigin.OfficeIMO);
        Assert.DoesNotContain(unconfigured.Capabilities, capability => capability.Id == "officeimo.reader.csv");

        OfficeDocumentReadResult document = configured.ReadDocument(
            Encoding.UTF8.GetBytes("name,value\nalpha,1\nbeta,2"),
            "data.csv");
        Assert.Equal(2, document.Chunks.Count);
    }

    [Fact]
    public void PresetCanOmitLegacyHandlersForApplicationOwnedRegistrations() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers(new ReaderAllOptions {
                IncludeLegacyWord = false,
                IncludeLegacySpreadsheet = false
            })
            .AddHandler(new ReaderHandlerRegistration {
                Id = "application.legacy-word",
                Kind = ReaderInputKind.Word,
                Extensions = new[] { ".wpd" },
                ReadStream = static (_, _, _, _) => Array.Empty<ReaderChunk>()
            })
            .AddHandler(new ReaderHandlerRegistration {
                Id = "application.legacy-sheet",
                Kind = ReaderInputKind.Excel,
                Extensions = new[] { ".wk1" },
                ReadStream = static (_, _, _, _) => Array.Empty<ReaderChunk>()
            })
            .Build();

        string[] ids = reader.Capabilities.Select(static capability => capability.Id).ToArray();
        Assert.DoesNotContain("officeimo.reader.word.legacy", ids);
        Assert.DoesNotContain("officeimo.reader.excel.legacy", ids);
        Assert.Contains("application.legacy-word", ids);
        Assert.Contains("application.legacy-sheet", ids);
    }

    [Fact]
    public void PresetPreservesOpenDocumentRoutingWhenContentIsPreferred() {
        OdtDocument text = OdtDocument.Create();
        text.AddParagraph("ODT semantic marker");
        OdsDocument spreadsheet = OdsDocument.Create();
        spreadsheet.AddSheet("Data").Cell(0, 0).Text("ODS semantic marker");
        OdpDocument presentation = OdpDocument.Create();
        presentation.AddSlide("Summary")
            .AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(12), OfficeLength.Centimeters(3)), "ODP semantic marker");
        var cases = new[] {
            (
                Name: "document.odt",
                CrossLabeledName: "document.ods",
                Bytes: text.ToBytes(),
                Marker: "ODT semantic marker",
                MediaType: "application/vnd.oasis.opendocument.text"),
            (
                Name: "document.ods",
                CrossLabeledName: "document.odp",
                Bytes: spreadsheet.ToBytes(),
                Marker: "ODS semantic marker",
                MediaType: "application/vnd.oasis.opendocument.spreadsheet"),
            (
                Name: "document.odp",
                CrossLabeledName: "document.odt",
                Bytes: presentation.ToBytes(),
                Marker: "ODP semantic marker",
                MediaType: "application/vnd.oasis.opendocument.presentation")
        };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers()
            .Build();

        foreach ((string name, string crossLabeledName, byte[] bytes, string marker, string mediaType) in cases) {
            ReaderDetectionResult detection = reader.Detect(bytes, name);

            Assert.Equal(ReaderInputKind.OpenDocument, detection.ExtensionKind);
            Assert.Equal(ReaderInputKind.OpenDocument, detection.ContentKind);
            Assert.Equal(ReaderInputKind.OpenDocument, detection.Kind);
            Assert.Equal(mediaType, detection.MediaType);
            Assert.Equal(ReaderDetectionConfidence.High, detection.Confidence);

            ReaderDetectionResult crossLabeled = reader.Detect(
                bytes,
                crossLabeledName,
                new ReaderDetectionOptions { Mode = ReaderDetectionMode.PreferContent });
            Assert.Equal(ReaderInputKind.OpenDocument, crossLabeled.ExtensionKind);
            Assert.Equal(ReaderInputKind.OpenDocument, crossLabeled.ContentKind);
            Assert.Equal(ReaderInputKind.OpenDocument, crossLabeled.Kind);
            Assert.Equal(mediaType, crossLabeled.MediaType);
            Assert.Contains("container:opendocument-mimetype", crossLabeled.Evidence);

            OfficeDocumentReadResult result = reader.ReadDocument(
                bytes,
                name,
                new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent });

            Assert.Equal(ReaderInputKind.OpenDocument, result.Kind);
            Assert.Contains("officeimo.reader.opendocument", result.CapabilitiesUsed);
            IEnumerable<string> extractedValues = result.Chunks.Select(chunk => chunk.Text)
                .Concat(result.Chunks
                    .SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>())
                    .SelectMany(table => table.Columns.Concat(table.Rows.SelectMany(row => row))));
            Assert.Contains(marker, string.Join("\n", extractedValues), StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData("document.odt", ReaderDetectionMode.ContentWhenUnknown)]
    [InlineData("document.blob", ReaderDetectionMode.ContentWhenUnknown)]
    [InlineData("document.zip", ReaderDetectionMode.PreferContent)]
    public void ZipOnlyRegistrationFallsBackForOpenDocumentStreams(
        string sourceName,
        ReaderDetectionMode detectionMode) {
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph("ZIP fallback marker");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddArchiveHandler()
            .Build();

        OfficeDocumentReadResult result = reader.ReadDocument(
            document.ToBytes(),
            sourceName,
            new ReaderOptions { DetectionMode = detectionMode });

        Assert.NotEmpty(result.Chunks);
        Assert.Contains(result.Chunks, chunk =>
            chunk.Location.Path?.Contains("::", StringComparison.Ordinal) == true);
    }

    [Fact]
    public void ZipOnlyRegistrationFallsBackForOpenDocumentPaths() {
        string path = Path.Combine(Path.GetTempPath(), $"officeimo-zip-fallback-{Guid.NewGuid():N}.odt");
        try {
            OdtDocument document = OdtDocument.Create();
            document.AddParagraph("ZIP path fallback marker");
            File.WriteAllBytes(path, document.ToBytes());
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
                .AddArchiveHandler()
                .Build();

            OfficeDocumentReadResult result = reader.ReadDocument(path);

            Assert.NotEmpty(result.Chunks);
            Assert.Contains(result.Chunks, chunk =>
                chunk.Location.Path?.Contains("::", StringComparison.Ordinal) == true);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    private static OneNoteNotebook CreateOneNoteNotebook() {
        var notebook = new OneNoteNotebook { Name = "Reader All" };
        var section = new OneNoteSection { Name = "Preset" };
        var page = new OneNotePage { Title = "OneNote preset" };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Reader All OneNote content" });
        page.DirectContent.Add(paragraph);
        section.Pages.Add(page);
        notebook.Sections.Add(section);
        return notebook;
    }

    private static void AssertOneNotePresetResult(OfficeDocumentReadResult result) {
        Assert.Equal(ReaderInputKind.OneNote, result.Kind);
        Assert.Contains("officeimo.reader.onenote", result.CapabilitiesUsed);
        Assert.NotEmpty(result.Chunks);
    }
}
