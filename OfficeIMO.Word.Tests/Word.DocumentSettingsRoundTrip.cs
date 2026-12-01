using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    private static readonly XNamespace Vml = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace Custom = "urn:officeimo:settings-round-trip";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Frame = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    [Fact]
    public void ReplacingBackgroundPreservesPendingTextAndOtherBackgroundMarkup() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        XElement alternate = new(Mc + "AlternateContent",
            new XAttribute(XNamespace.Xmlns + "w14", W14),
            new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "choice", "kept")),
            new XElement(Mc + "Fallback", new XElement(Custom + "fallback", "kept")));
        EditPart(fixture, "word/document.xml", root => root.AddFirst(new XElement(W + "background",
            new XAttribute(W + "color", "224466"),
            new XElement(Vml + "background", new XAttribute("id", "_x0000_s1025")),
            new XElement(Custom + "marker", "kept"),
            alternate)));
        byte[] imageBytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Images", "BackgroundImage.png"));
        using var document = WordDocument.Load(fixture);
        WordParagraph retained = document.Paragraphs.First(paragraph => paragraph.Text == "This is more");
        WordBackground background = document.Background;
        retained.Text = "Pending edit";

        using (var picture = new MemoryStream(imageBytes, writable: false)) {
            background.SetImage(picture, "BackgroundImage.png", OfficeLength.Pixels(60), OfficeLength.Pixels(80));
        }

        Assert.Null(background.Color);
        Assert.Equal("Pending edit", retained.Text);
        retained.Text = "Edited after replacing the background";
        Assert.Empty(document.OpenXmlSdkFallbacks);
        byte[] saved = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using var reopened = WordDocument.Load(new MemoryStream(saved));
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Edited after replacing the background");
        Assert.Null(reopened.Background.Color);

        using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        MainDocumentPart main = package.MainDocumentPart!;
        XElement root = XElement.Parse(main.Document.OuterXml);
        XElement savedBackground = Assert.Single(root.Elements(W + "background"));
        Assert.Null(savedBackground.Attribute(W + "color"));
        Assert.Equal("_x0000_s1025", (string?)savedBackground.Element(Vml + "background")?.Attribute("id"));
        Assert.Equal("kept", (string?)savedBackground.Element(Custom + "marker"));
        XElement savedAlternate = Assert.Single(savedBackground.Elements(Mc + "AlternateContent"));
        Assert.Equal("kept", (string?)savedAlternate.Element(Mc + "Choice")?.Element(Custom + "choice"));
        Assert.Equal("kept", (string?)savedAlternate.Element(Mc + "Fallback")?.Element(Custom + "fallback"));
        XElement drawing = Assert.Single(savedBackground.Elements(W + "drawing"));
        XElement anchor = Assert.Single(drawing.Elements(Frame + "anchor"));
        Assert.Equal("1", (string?)anchor.Attribute("behindDoc"));
        XElement extent = Assert.Single(anchor.Elements(Frame + "extent"));
        Assert.Equal("571500", (string?)extent.Attribute("cx"));
        Assert.Equal("762000", (string?)extent.Attribute("cy"));
        string imageId = (string)Assert.Single(drawing.Descendants(Drawing + "blip")).Attribute(Relationships + "embed")!;
        using var embedded = Assert.IsType<ImagePart>(main.GetPartById(imageId)).GetStream();
        using var stored = new MemoryStream();
        embedded.CopyTo(stored);
        Assert.Equal(imageBytes, stored.ToArray());
        Assert.NotNull(main.DocumentSettingsPart!.Settings.DisplayBackgroundShape);
    }

    [Theory]
    [InlineData("DocumentWithFootNotes.docx", "This is more", true)]
    [InlineData("WordPageFootnotes/richnote-picture-internal-link.docx", "BODY ANCHOR", false)]
    public void EndnotePlacementSurvivesSectionInsertionAndPreservesSettings(
        string fixtureName, string paragraphText, bool hasEndnoteSettings) {
        using MemoryStream fixture = CopyFixture(fixtureName);
        EditPart(fixture, "word/settings.xml", root => root.Add(
            new XElement(Custom + "marker", "kept"),
            new XElement(Mc + "AlternateContent",
                new XAttribute(XNamespace.Xmlns + "w14", W14),
                new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "choice", "kept")),
                new XElement(Mc + "Fallback", new XElement(Custom + "fallback", "kept")))));
        using var document = WordDocument.Load(fixture);
        WordEndnoteSettings retained = document.EndnoteSettings;
        WordParagraph paragraph = document.Paragraphs.First(item => item.Text == paragraphText);
        paragraph.Text = "Pending note edit";
        retained.StartNumber = 4;
        retained.Position = WordEndnotePosition.SectionEnd;
        WordSection added = document.AddSection();
        added.EndnoteSettings.StartNumber = 9;
        retained.Position = null;
        Assert.Equal(WordEndnotePosition.DocumentEnd, added.EndnoteSettings.Position);
        added.EndnoteSettings.Position = WordEndnotePosition.SectionEnd;
        Assert.Equal(WordEndnotePosition.SectionEnd, retained.Position);
        Assert.Equal(4, retained.StartNumber);
        Assert.Empty(document.OpenXmlSdkFallbacks);

        byte[] saved = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using var reopened = WordDocument.Load(new MemoryStream(saved));
        Assert.Contains(reopened.Paragraphs, item => item.Text == "Pending note edit");
        Assert.All(reopened.Sections, section => Assert.Equal(WordEndnotePosition.SectionEnd, section.EndnoteSettings.Position));
        Assert.Equal(4, reopened.EndnoteSettings.StartNumber);
        Assert.Equal(9, reopened.Sections.Last().EndnoteSettings.StartNumber);

        using var archive = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        using Stream settings = archive.GetEntry("word/settings.xml")!.Open();
        XElement root = XElement.Load(settings);
        XElement endnotes = Assert.Single(root.Elements(W + "endnotePr"));
        Assert.Equal("sectEnd", (string?)Assert.Single(endnotes.Elements(W + "pos")).Attribute(W + "val"));
        Assert.Equal(hasEndnoteSettings ? new[] { "-1", "0" } : Array.Empty<string>(),
            endnotes.Elements(W + "endnote").Select(note => (string)note.Attribute(W + "id")!));
        if (hasEndnoteSettings) Assert.NotNull(root.Element(W14 + "docId"));
        Assert.Equal("kept", (string?)root.Element(Custom + "marker"));
        XElement alternate = Assert.Single(root.Elements(Mc + "AlternateContent"));
        Assert.Equal("kept", (string?)alternate.Element(Mc + "Choice")?.Element(Custom + "choice"));
        Assert.Equal("kept", (string?)alternate.Element(Mc + "Fallback")?.Element(Custom + "fallback"));
    }

    [Fact]
    public void CorePropertiesKeepPendingEditsAndUneditedDatesAcrossASectionInsertion() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using var document = WordDocument.Load(fixture);
        WordBuiltinDocumentProperties retained = document.Properties;
        DateTime? creation = retained.Created;
        WordParagraph paragraph = document.Paragraphs.First(item => item.Text == "This is more");
        paragraph.Text = "Pending properties edit";
        retained.Title = "Quarterly notes";
        document.AddSection();
        var modified = new DateTime(2026, 2, 17, 15, 20, 0, DateTimeKind.Utc);
        retained.Modified = modified;
        Assert.Equal(DateTimeKind.Utc, retained.Modified?.Kind);
        Assert.Equal(modified, retained.Modified);
        retained.Keywords = null;
        retained.Description = " \t ";
        Assert.Equal(" \t ", retained.Description);

        byte[] saved = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using var reopened = WordDocument.Load(new MemoryStream(saved));
        Assert.Equal("Quarterly notes", reopened.Properties.Title);
        Assert.Equal(creation, reopened.Properties.Created);
        Assert.Equal(retained.Modified?.ToUniversalTime(), reopened.Properties.Modified?.ToUniversalTime());
        Assert.Equal(string.Empty, reopened.Properties.Description);
        Assert.Null(reopened.Properties.Keywords);
        Assert.Contains(reopened.Paragraphs, item => item.Text == "Pending properties edit");
    }

    [Fact]
    public void SavedBodyTablesKeepCellContentAndPendingBodyText() {
        using MemoryStream fixture = CopyFixture("DocumentWithTables.docx");
        using var document = WordDocument.Load(fixture);
        WordParagraph retained = document.AddParagraph("A pending edit");
        retained.Text = "Pending table fixture edit";
        document.AddSection();
        retained.Text = "Retained body edit";

        byte[] saved = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using var reopened = WordDocument.Load(new MemoryStream(saved));
        Assert.Contains(reopened.Paragraphs, item => item.Text == "Retained body edit");

        using var originalPackage = WordprocessingDocument.Open(fixture, false);
        using var savedPackage = WordprocessingDocument.Open(new MemoryStream(saved), false);
        XName table = W + "tbl";
        XElement originalBody = XElement.Parse(originalPackage.MainDocumentPart!.Document.Body!.OuterXml);
        XElement savedBody = XElement.Parse(savedPackage.MainDocumentPart!.Document.Body!.OuterXml);
        Assert.NotEmpty(originalBody.Descendants(table));
        Assert.Equal(originalBody.Descendants(table).Select(element => element.Value),
            savedBody.Descendants(table).Select(element => element.Value));
    }

    [Theory]
    [InlineData("word", false, false)]
    [InlineData("custom", true, false)]
    [InlineData("custom", false, true)]
    public void RelocatedMainPartKeepsItsSettingsRelationshipAndPendingEdits(string directory, bool createSettings, bool renameSettings) {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        string mainPart = $"{directory}/report.xml";
        string mainRelationships = $"{directory}/_rels/report.xml.rels";
        string settings = renameSettings ? $"{directory}/vendor:settings.xml" : "word/settings.xml";
        using (var archive = new ZipArchive(fixture, ZipArchiveMode.Update, leaveOpen: true)) {
            Move("word/document.xml", mainPart);
            Move("word/_rels/document.xml.rels", mainRelationships);
            if (createSettings) archive.GetEntry("word/settings.xml")!.Delete();
            if (renameSettings) Move("word/settings.xml", settings);

            void Move(string oldName, string newName) {
                ZipArchiveEntry entry = archive.GetEntry(oldName)!;
                using (Stream input = entry.Open())
                using (Stream output = archive.CreateEntry(newName).Open()) input.CopyTo(output);
                entry.Delete();
            }
        }
        EditPart(fixture, "[Content_Types].xml", root => {
            Assert.Single(root.Elements(), item => (string?)item.Attribute("PartName") == "/word/document.xml")
                .SetAttributeValue("PartName", "/" + mainPart);
            XElement settingsType = Assert.Single(root.Elements(), item => (string?)item.Attribute("PartName") == "/word/settings.xml");
            if (createSettings) settingsType.Remove();
            if (renameSettings) settingsType.SetAttributeValue("PartName", "/" + settings);
        });
        EditPart(fixture, "_rels/.rels", root => {
            XElement main = Assert.Single(root.Elements(), item => ((string?)item.Attribute("Type"))?.EndsWith("/officeDocument", StringComparison.Ordinal) == true);
            main.SetAttributeValue("Target", mainPart);
        });
        if (directory != "word") EditPart(fixture, mainRelationships, root => {
            foreach (XElement relationship in root.Elements().ToArray()) {
                if (((string?)relationship.Attribute("Type"))?.EndsWith("/settings", StringComparison.Ordinal) == true) {
                    if (createSettings) {
                        relationship.Remove();
                        continue;
                    }
                    if (renameSettings) {
                        relationship.SetAttributeValue("Target", "/" + settings);
                        continue;
                    }
                }
                if ((string?)relationship.Attribute("TargetMode") == "External") continue;
                string target = (string)relationship.Attribute("Target")!;
                if (!target.StartsWith("/", StringComparison.Ordinal)) relationship.SetAttributeValue("Target", "../word/" + target);
            }
        });

        using var document = WordDocument.Load(fixture);
        WordParagraph retained = document.AddParagraph("Pending edit");
        document.AddSection();
        document.EndnoteSettings.Position = WordEndnotePosition.SectionEnd;
        document.DocumentVariables["Draft"] = "Pending";
        retained.Text = "Retained edit";

        byte[] saved = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using var reopened = WordDocument.Load(new MemoryStream(saved));
        Assert.Contains(reopened.Paragraphs, item => item.Text == "Retained edit");
        Assert.All(reopened.Sections, section => Assert.Equal(WordEndnotePosition.SectionEnd, section.EndnoteSettings.Position));
        Assert.Equal("Pending", reopened.DocumentVariables["Draft"]);
        using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        Assert.Equal("/" + mainPart, package.MainDocumentPart!.Uri.ToString());
        Assert.NotNull(package.MainDocumentPart!.DocumentSettingsPart);
        Assert.Equal("/" + settings, package.MainDocumentPart.DocumentSettingsPart!.Uri.ToString());
        Assert.NotNull(package.MainDocumentPart.FootnotesPart);
    }

    [Fact]
    public void SaveKeepsTableRowsAndCellsInNoteCompatibilityMarkup() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XNamespace vendor = "urn:officeimo:test:note";
        EditPart(fixture, "word/footnotes.xml", root => {
            XElement note = root.Elements(W + "footnote").First(item => item.Attribute(W + "type") == null);
            XElement Cell(string text) => new XElement(W + "tc",
                new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", text))));
            var choice = new XElement(mc + "Choice", new XAttribute("Requires", "noteVendor"),
                new XElement(W + "tr", Cell("Unselected row")));
            var fallback = new XElement(mc + "Fallback", new XElement(W + "tr",
                new XElement(vendor + "cellWrapper", Cell("Opaque cell"))));
            note.Add(new XElement(W + "tbl", new XElement(mc + "AlternateContent",
                new XAttribute(XNamespace.Xmlns + "noteVendor", vendor), choice, fallback)));
        });

        using var document = WordDocument.Load(fixture);
        WordParagraph paragraph = document.AddParagraph("Pending edit");
        document.AddSection();
        paragraph.Text = "Retained note fixture edit";
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using var reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.Paragraphs, item => item.Text == "Retained note fixture edit");
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream notes = zip.GetEntry("word/footnotes.xml")!.Open();
        XElement table = Assert.Single(XDocument.Load(notes).Descendants(W + "tbl"));
        Assert.Equal("Unselected row", table.Descendants(mc + "Choice").Single().Value);
        Assert.Equal("Opaque cell", table.Descendants(vendor + "cellWrapper").Single().Value);
    }

    [Theory]
    [InlineData(".docm", DocumentFormat.OpenXml.WordprocessingDocumentType.MacroEnabledDocument)]
    [InlineData(".dotx", DocumentFormat.OpenXml.WordprocessingDocumentType.Template)]
    [InlineData(".dotm", DocumentFormat.OpenXml.WordprocessingDocumentType.MacroEnabledTemplate)]
    public async Task SaveCopyQueuesTocAndSetsTheTargetPackageType(string extension, DocumentFormat.OpenXml.WordprocessingDocumentType type) {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using var document = WordDocument.Load(fixture);
        WordParagraph retained = document.AddParagraph("Report heading");
        document.AddTableOfContent(insertAtTop: true);
        Assert.Empty(document.OpenXmlSdkFallbacks);
        document.AutoUpdateToc = true;
        document.AddSection();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        retained.Text = "Updated report heading";
        Assert.Empty(document.OpenXmlSdkFallbacks);
        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + extension);
        try {
            await document.SaveCopyAsync(destination);
            Assert.Empty(document.OpenXmlSdkFallbacks);
            using (var saved = WordprocessingDocument.Open(destination, false)) {
                Assert.Equal(type, saved.DocumentType);
                Assert.NotNull(saved.MainDocumentPart!.FootnotesPart);
                Assert.NotNull(saved.MainDocumentPart.DocumentSettingsPart!.Settings
                    .GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.UpdateFieldsOnOpen>());
                Assert.Contains("Updated report heading", saved.MainDocumentPart.Document.InnerText);
            }
            using (var reopened = WordDocument.Load(destination)) {
                Assert.Equal(extension, reopened.SourceFormatDescriptor.Extension);
                Assert.True(reopened.IsSdkDeferred);
            }
            using var originalType = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            Assert.Equal(DocumentFormat.OpenXml.WordprocessingDocumentType.Document, originalType.DocumentType);
        } finally {
            File.Delete(destination);
        }
    }

    [Fact]
    public void TemplateFixtureReadsAndWritesItsOwnedMainPart() {
        using MemoryStream fixture = CopyFixture("ExampleTemplate.dotx");
        using var document = WordDocument.Load(fixture);
        Assert.Equal(".dotx", document.SourceFormatDescriptor.Extension);
        Assert.True(document.IsSdkDeferred);
        WordParagraph retained = document.AddParagraph("Report heading");
        document.AddSection();
        retained.Text = "Updated template paragraph";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Empty(document.OpenXmlSdkFallbacks);
        Assert.Equal(".dotx", reopened.SourceFormatDescriptor.Extension);
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Updated template paragraph");
        Assert.True(reopened.IsSdkDeferred);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task EncryptedSaveRetainsTheOwnedPackageAndPendingEdits(bool asynchronously, bool toFile) {
        const string password = "fixture-password";
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using var document = WordDocument.Load(fixture);
        WordParagraph retained = document.AddParagraph("Pending edit");
        document.AddSection();
        retained.Text = "Encrypted notes";
        var options = new WordSaveOptions { Password = password };
        using var stream = new MemoryStream();
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try {
            if (toFile) {
                if (asynchronously) await document.SaveAsync(path, options);
                else document.Save(path, options);
                using Stream saved = File.OpenRead(path);
                saved.CopyTo(stream);
            } else {
                if (asynchronously) await document.SaveAsync(stream, options);
                else document.Save(stream, options);
            }

            Assert.Empty(document.OpenXmlSdkFallbacks);
            using var reopening = new MemoryStream(stream.ToArray());
            using var reopened = WordDocument.Load(reopening, new WordLoadOptions { Password = password });
            Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Encrypted notes");
            Assert.Equal(2, reopened.Sections.Count);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void CreatedTemplateKeepsImportedStylesAfterAnOperationOpensTheSdk() {
        var creation = new WordCreateOptions { DocumentType = WordDocumentType.Template };
        using (var defaultTemplate = WordDocument.Create(creation)) {
            Assert.False(defaultTemplate.HasMacros);
            defaultTemplate.AddTable(1, 1, WordTableStyle.TableGrid);
        }

        using MemoryStream fixture = CopyFixture("ExampleTemplate.dotx");
        using var source = WordDocument.Load(fixture);
        source.Styles.AddParagraphStyle("ImportedTemplateStyle").Bold = true;
        using var document = WordDocument.Create(creation);
        document.Styles.Import(source, styleIds: new[] { "ImportedTemplateStyle" });
        Assert.True(document.IsSdkDeferred);

        Assert.False(document.HasMacros);
        document.AddTable(1, 1, WordTableStyle.TableGrid);
        const string password = "fixture-password";
        byte[] bytes = document.ToBytes(new WordSaveOptions { Password = password });
        using var reopened = WordDocument.Load(new MemoryStream(bytes), new WordLoadOptions { Password = password });
        Assert.True(reopened.Styles.Contains("ImportedTemplateStyle"));
    }

    [Fact]
    public async Task CanceledEncryptedStreamSaveLeavesDocumentVariablesPending() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using var document = WordDocument.Load(fixture);
        document.DocumentVariables["PendingCancellation"] = "value";
        Assert.True(document.GetSettingsRoot().Child(W.NamespaceName, "docVars").IsNone);
        Assert.True(document.IsSdkDeferred);
        byte[] original = { 1, 2 };
        using var output = new MemoryStream(original);
        using var canceled = new CancellationTokenSource();
        canceled.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            document.SaveAsync(output, new WordSaveOptions { Password = "fixture-password" }, canceled.Token));
        Assert.True(document.GetSettingsRoot().Child(W.NamespaceName, "docVars").IsNone);
        Assert.Equal("value", document.DocumentVariables["PendingCancellation"]);
        Assert.Equal(original, output.ToArray());
    }

    private static MemoryStream CopyFixture(string name) {
        var stream = new MemoryStream();
        using FileStream file = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Documents", name));
        file.CopyTo(stream);
        stream.Position = 0;
        return stream;
    }

    private static void EditPart(MemoryStream fixture, string path, Action<XElement> edit) {
        using (var package = new ZipArchive(fixture, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = package.GetEntry(path)!;
            XDocument xml;
            using (Stream input = entry.Open()) xml = XDocument.Load(input, LoadOptions.PreserveWhitespace);
            edit(xml.Root!);
            entry.Delete();
            using Stream output = package.CreateEntry(path).Open();
            xml.Save(output, SaveOptions.DisableFormatting);
        }
        fixture.Position = 0;
    }
}
