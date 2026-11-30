using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// Speaker notes are created, rewritten and read without the SDK, writing the same notes slides as through it.
/// </summary>
public class PowerPointNotesWithoutSdkTests {
    [Fact]
    public void AddsANotesBodyBeforeTerminalExtensionsAndIgnoresTheirDrawingIds() {
        using var authored = PowerPointDocument.Create();
        authored.AddSlide().Notes.Text = "Old notes";
        using var fixture = new MemoryStream();
        fixture.Write(authored.ToBytes());
        fixture.Position = 0;
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace vendor = "urn:officeimo:fixtures:notes";
        const string notes = "ppt/notesSlides/notesSlide1.xml";
        using (var archive = new ZipArchive(fixture, ZipArchiveMode.Update, leaveOpen: true)) {
            Rewrite(archive, notes, root => {
                XElement tree = root.Element(p + "cSld")!.Element(p + "spTree")!;
                tree.Elements(p + "sp").Remove();
                tree.Add(new XElement(p + "extLst", new XElement(p + "ext", new XAttribute("uri", vendor.NamespaceName),
                    new XElement(vendor + "metadata", new XElement(p + "sp", new XElement(p + "cNvPr",
                        new XAttribute("id", uint.MaxValue), new XAttribute("name", "Extension drawing")))))));
            });
        }
        fixture.Position = 0;
        using var presentation = PowerPointDocument.Load(fixture);
        presentation.Slides[0].Notes.Text = "New speaker notes";
        byte[] bytes = presentation.ToBytes();
        Assert.False(presentation.IsSdkLoaded);

        using var saved = new ZipArchive(new MemoryStream(bytes, writable: false));
        using Stream notesXml = saved.GetEntry(notes)!.Open();
        XElement drawing = XElement.Load(notesXml).Element(p + "cSld")!.Element(p + "spTree")!;
        Assert.Equal(new[] { p + "nvGrpSpPr", p + "grpSpPr", p + "sp", p + "extLst" }, drawing.Elements().Select(child => child.Name));
        Assert.Equal("2", (string?)drawing.Element(p + "sp")?.Element(p + "nvSpPr")?.Element(p + "cNvPr")?.Attribute("id"));
        Assert.Equal(uint.MaxValue, (uint?)drawing.Element(p + "extLst")?.Descendants(p + "cNvPr").Single().Attribute("id"));
        using var package = PresentationDocument.Open(new MemoryStream(bytes, writable: false), false);
        Assert.Empty(new OpenXmlValidator().Validate(package));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void WritesNotesWhenThePresentationHasNoTheme(bool existingNotes, bool retainMaster) {
        using var initial = PowerPointDocument.Create();
        PowerPointSlide original = initial.AddSlide();
        if (retainMaster) original.Notes.Text = "Original notes";
        using var input = new MemoryStream();
        initial.Save(input);
        input.Position = 0;
        using (var fixture = PresentationDocument.Open(input, true)) {
            PresentationPart presentation = fixture.PresentationPart!;
            presentation.DeletePart(presentation.ThemePart!);
            if (retainMaster) {
                NotesMasterPart master = presentation.NotesMasterPart!;
                master.DeletePart(master.ThemePart!);
                if (!existingNotes) {
                    SlidePart slidePart = Assert.Single(presentation.SlideParts);
                    slidePart.DeletePart(slidePart.NotesSlidePart!);
                }
            } else {
                if (presentation.NotesMasterPart is { } master) presentation.DeletePart(master);
                presentation.Presentation!.NotesMasterIdList?.Remove();
            }
        }
        input.Position = 0;
        using var document = PowerPointDocument.Load(input);
        PowerPointSlide slide = Assert.Single(document.Slides);
        slide.Notes.Text = "New speaker notes";
        Assert.Equal("New speaker notes", slide.Notes.Text);
        Assert.False(document.IsSdkLoaded);

        using var saved = PresentationDocument.Open(new MemoryStream(document.ToBytes()), false);
        PresentationPart output = saved.PresentationPart!;
        Assert.NotNull(output.ThemePart?.Theme);
        NotesMasterPart notesMaster = Assert.IsType<NotesMasterPart>(output.NotesMasterPart);
        Assert.NotNull(notesMaster.ThemePart?.Theme);
        Assert.NotEqual(output.ThemePart!.Uri, notesMaster.ThemePart!.Uri);
        Assert.Same(notesMaster, Assert.Single(output.SlideParts).NotesSlidePart!.NotesMasterPart);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExistingNotesRecoverTheirSlideMasterAndThemeLinks(bool emptyNotes) {
        using var source = new MemoryStream();
        using (var presentation = PowerPointDocument.Create()) {
            presentation.AddSlide().Notes.Text = "Original notes";
            byte[] bytes = presentation.ToBytes();
            source.Write(bytes, 0, bytes.Length);
        }
        source.Position = 0;
        using (var fixture = PresentationDocument.Open(source, true)) {
            var presentation = fixture.PresentationPart!;
            NotesSlidePart notes = Assert.Single(presentation.SlideParts).NotesSlidePart!;
            if (emptyNotes) {
                using var empty = new MemoryStream();
                notes.FeedData(empty);
            }
            Assert.True(notes.DeletePart(notes.SlidePart!));
            Assert.True(notes.DeletePart(notes.NotesMasterPart!));
            NotesMasterPart master = presentation.NotesMasterPart!;
            Assert.True(master.DeletePart(master.ThemePart!));
            presentation.Presentation!.NotesMasterIdList!.Remove();
        }

        using var subject = PowerPointDocument.Load(new MemoryStream(source.ToArray()));
        PowerPointNotes speakerNotes = Assert.Single(subject.Slides).Notes;
        Assert.Equal(emptyNotes ? string.Empty : "Original notes", speakerNotes.Text);
        speakerNotes.Text = "Updated notes";
        byte[] saved = subject.ToBytes();
        Assert.False(subject.IsSdkLoaded);
        using var inspected = PresentationDocument.Open(new MemoryStream(saved), false);
        PresentationPart main = inspected.PresentationPart!;
        SlidePart slide = Assert.Single(main.SlideParts);
        NotesSlidePart restored = slide.NotesSlidePart!;
        Assert.Same(slide, restored.SlidePart);
        Assert.Same(main.NotesMasterPart, restored.NotesMasterPart);
        Assert.NotNull(restored.NotesMasterPart!.ThemePart);
        Assert.Contains("Updated notes", restored.NotesSlide!.InnerText);
        Assert.Empty(subject.ValidateDocument());
    }

    [Fact]
    public void NotesEditsWriteTheSameNotesWithoutTheSdk() {
        byte[] source = CreateDeck();

        byte[] throughSdk;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            _ = presentation.OpenXmlDocument;
            Edit(presentation);
            throughSdk = presentation.ToBytes();
        }
        byte[] withoutSdk;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            Edit(presentation);
            Assert.False(presentation.IsSdkLoaded, string.Join("; ", presentation.Diagnostics.Select(diagnostic => diagnostic.Message)));
            withoutSdk = presentation.ToBytes();
        }

        Assert.Equal(PowerPointTablesWithoutSdkTests.Parts(throughSdk, "ppt/notesSlides/notesSlide"), PowerPointTablesWithoutSdkTests.Parts(withoutSdk, "ppt/notesSlides/notesSlide"));
        Assert.Equal(SlideRelationships(throughSdk), SlideRelationships(withoutSdk));
    }

    [Fact]
    public void ReadingNotesMatchesTheSdk() {
        byte[] edited;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()))) {
            Edit(presentation);
            edited = presentation.ToBytes();
        }

        using var loaded = PowerPointDocument.Load(new MemoryStream(edited));
        string[] read = loaded.Slides.Select(Describe).ToArray();
        Assert.False(loaded.IsSdkLoaded);
        _ = loaded.OpenXmlDocument;
        Assert.Equal(loaded.Slides.Select(Describe).ToArray(), read);
    }

    [Fact]
    public void NotesOnAPresentationWithoutANotesMasterAddTheSameMasterWithoutTheSdk() {
        byte[] source = WithoutNotesMaster(CreateDeck());

        byte[] throughSdk;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            _ = presentation.OpenXmlDocument;
            presentation.Slides[0].Notes.Text = "Speaker notes";
            throughSdk = presentation.ToBytes();
        }
        byte[] withoutSdk;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            presentation.Slides[0].Notes.Text = "Speaker notes";
            Assert.False(presentation.IsSdkLoaded, string.Join("; ", presentation.Diagnostics.Select(diagnostic => diagnostic.Message)));
            withoutSdk = presentation.ToBytes();
        }

        Assert.Equal(PowerPointTablesWithoutSdkTests.Parts(throughSdk, "ppt/notesMasters/notesMaster"), PowerPointTablesWithoutSdkTests.Parts(withoutSdk, "ppt/notesMasters/notesMaster"));
        using var reopened = PowerPointDocument.Load(new MemoryStream(withoutSdk));
        var presentationPart = reopened.OpenXmlDocument.PresentationPart!;
        var master = presentationPart.NotesMasterPart!;
        Assert.NotNull(master.ThemePart?.Theme);
        Assert.Equal(presentationPart.GetIdOfPart(master), Assert.Single(presentationPart.Presentation!.NotesMasterIdList!.ChildElements).GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Value);
        Assert.Same(master, presentationPart.SlideParts.Single(slide => slide.NotesSlidePart != null).NotesSlidePart!.NotesMasterPart);
        Assert.Equal("Speaker notes", reopened.Slides[0].Notes.Text);
    }

    [Fact]
    public void NotesTextKeptFromARemovedSlideThrowsAndNeverReachesNewNotes() {
        byte[] source;
        using (var created = PowerPointDocument.Create()) {
            created.AddSlide().Notes.Text = "Old notes";
            created.AddSlide();
            source = created.ToBytes();
        }

        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            PowerPointParagraph paragraph = presentation.Slides[0].Notes.Paragraphs[0];
            PowerPointTextRun run = paragraph.Runs[0];
            presentation.RemoveSlide(0);
            // The remaining slide's new notes can take the removed notes' part name.
            presentation.Slides[0].Notes.Text = "New notes";

            Assert.Throws<InvalidOperationException>(() => run.Text = "Edited");
            Assert.Throws<InvalidOperationException>(() => run.SetHyperlink("https://example.com"));
            Assert.Throws<InvalidOperationException>(() => paragraph.Text);
            Assert.False(presentation.IsSdkLoaded);
            _ = presentation.OpenXmlDocument;
            Assert.Throws<InvalidOperationException>(() => run.Text);
            saved = presentation.ToBytes();
        }

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        Assert.Equal("New notes", reopened.Slides[0].Notes.Text);
        var notesPart = reopened.OpenXmlDocument.PresentationPart!.SlideParts.Single().NotesSlidePart!;
        Assert.Empty(notesPart.HyperlinkRelationships);
    }

    [Fact]
    public void ANotesRelationshipToAPartThatIsNotNotesReadsAsNoNotes() {
        byte[] source = CreateDeck();
        var output = new MemoryStream();
        output.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            Rewrite(archive, "ppt/slides/_rels/slide1.xml.rels", root => root.Add(new XElement(root.GetDefaultNamespace() + "Relationship",
                new XAttribute("Id", "rId90"),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"),
                new XAttribute("Target", "slide2.xml"))));
        }

        using var presentation = PowerPointDocument.Load(new MemoryStream(output.ToArray()));
        PowerPointSlide slide = presentation.Slides[0];
        Assert.False(slide.HasSpeakerNotes);
        Assert.False(slide.Notes.TryGetText(out _));
        Assert.False(slide.Notes.TryGetExistingText(out _));
        Assert.Empty(slide.Notes.Paragraphs);
        Assert.Equal(string.Empty, slide.GetSpeakerNotesText());
    }

    [Fact]
    public void WritingNotesReplacesANotesRelationshipToAPartThatIsNotNotes() {
        byte[] source = CreateDeck();
        var output = new MemoryStream();
        output.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            Rewrite(archive, "ppt/slides/_rels/slide1.xml.rels", root => root.Add(new XElement(root.GetDefaultNamespace() + "Relationship",
                new XAttribute("Id", "rId90"),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"),
                new XAttribute("Target", "slide2.xml"))));
        }

        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(output.ToArray()))) {
            presentation.Slides[0].Notes.Text = "Notes";
            Assert.False(presentation.IsSdkLoaded, string.Join("; ", presentation.Diagnostics.Select(diagnostic => diagnostic.Message)));
            saved = presentation.ToBytes();
        }

        using var archiveOut = new ZipArchive(new MemoryStream(saved));
        XElement relationships;
        using (Stream stream = archiveOut.GetEntry("ppt/slides/_rels/slide1.xml.rels")!.Open()) relationships = XElement.Load(stream);
        XElement notes = Assert.Single(relationships.Elements(), element => ((string?)element.Attribute("Type"))?.EndsWith("/notesSlide", StringComparison.Ordinal) == true);
        Assert.Contains("notesSlide", (string)notes.Attribute("Target")!, StringComparison.Ordinal);
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        Assert.Equal("Notes", reopened.Slides[0].Notes.Text);
        Assert.Equal(3, reopened.Slides.Count);
    }

    [Fact]
    public void AMisdirectedNotesRelationshipIsKeptWhenTheNotesMasterIsUnlisted() {
        byte[] source = CreateDeck();
        var output = new MemoryStream();
        output.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            Rewrite(archive, "ppt/slides/_rels/slide1.xml.rels", root => root.Add(new XElement(root.GetDefaultNamespace() + "Relationship",
                new XAttribute("Id", "rId90"),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"),
                new XAttribute("Target", "slide2.xml"))));
            Rewrite(archive, "ppt/presentation.xml", root => root.Elements(root.Name.Namespace + "notesMasterIdLst").Elements().Remove());
        }
        byte[] edited = output.ToArray();

        // Nothing can add the notes here, so the package path backs off and leaves the slide's relationships as they were.
        using var presentation = PowerPointDocument.Load(new MemoryStream(edited));
        PowerPointSlide slide = presentation.Slides[0];
        Assert.Null(presentation.TryCreatePackageNotes(slide.PackagePartName!));
        Assert.False(slide.PartRef.RelatedPart(OfficeIMO.PowerPoint.OpenXml.PowerPointPartRef.NotesSlideRelationshipType).IsNone);
    }

    [Fact]
    public void LargeNotesReadThroughThePackage() {
        string text = new('x', 17 * 1024 * 1024);
        byte[] source;
        using (var created = PowerPointDocument.Create()) {
            created.AddSlide().Notes.Text = text;
            source = created.ToBytes();
        }

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        PowerPointSlide slide = presentation.Slides[0];
        Assert.True(slide.HasSpeakerNotes);
        Assert.Equal(text.Length, slide.GetSpeakerNotesText().Length);
        Assert.Single(slide.Notes.Paragraphs);
        Assert.True(slide.Notes.TryGetText(out string read));
        Assert.Equal(text.Length, read.Length);
        Assert.False(presentation.IsSdkLoaded);
    }

    private static void Edit(PowerPointDocument presentation) {
        PowerPointSlide[] slides = presentation.Slides.ToArray();
        slides[0].Notes.Text = "First point\nSecond point";
        IReadOnlyList<PowerPointParagraph> paragraphs = slides[1].Notes.SetParagraphs(new[] { "Opening", "Closing" });
        paragraphs[1].Runs[0].Bold = true;
        slides[1].Notes.Text = slides[1].Notes.Text + "\nAdded";
        // The third slide keeps no notes.
    }

    private static string Describe(PowerPointSlide slide) {
        bool hasText = slide.Notes.TryGetText(out string text);
        bool hasExisting = slide.Notes.TryGetExistingText(out string existing);
        return string.Join("|", slide.HasSpeakerNotes, slide.GetSpeakerNotesText(), hasText, text, hasExisting, existing,
            string.Join("/", slide.Notes.Paragraphs.Select(paragraph => paragraph.Text + ":" + paragraph.Runs.Any(run => run.Bold))));
    }

    private static byte[] CreateDeck() {
        using var presentation = PowerPointDocument.Create();
        for (int index = 0; index < 3; index++) presentation.AddSlide().AddTextBox("Slide " + index);
        return presentation.ToBytes();
    }

    // Each slide's relationships as id, type and the part they resolve to; the SDK writes absolute targets where the
    // package writes relative ones.
    private static string[] SlideRelationships(byte[] package) {
        using var archive = new ZipArchive(new MemoryStream(package));
        var result = new List<string>();
        foreach (ZipArchiveEntry entry in archive.Entries.Where(entry => entry.FullName.StartsWith("ppt/slides/_rels/", StringComparison.Ordinal)).OrderBy(entry => entry.FullName, StringComparer.Ordinal)) {
            XElement root;
            using (Stream stream = entry.Open()) root = XElement.Load(stream);
            foreach (XElement relationship in root.Elements().OrderBy(element => (string?)element.Attribute("Id"), StringComparer.Ordinal)) {
                string target = (string)relationship.Attribute("Target")!;
                string resolved = target.StartsWith("/", StringComparison.Ordinal) ? target : new Uri(new Uri("http://package/ppt/slides/"), target).AbsolutePath;
                result.Add(entry.FullName + "|" + (string?)relationship.Attribute("Id") + "|" + (string?)relationship.Attribute("Type") + "|" + resolved);
            }
        }
        return result.ToArray();
    }

    // The deck without its notes master: the parts, their relationships, content types and the presentation's list.
    private static byte[] WithoutNotesMaster(byte[] package) {
        var output = new MemoryStream();
        output.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            string[] removed = archive.Entries.Where(entry => entry.FullName.StartsWith("ppt/notesMasters/", StringComparison.Ordinal)).Select(entry => entry.FullName).ToArray();
            foreach (string name in removed) archive.GetEntry(name)!.Delete();
            Rewrite(archive, "ppt/_rels/presentation.xml.rels", root => root.Elements().Where(element => ((string?)element.Attribute("Type"))?.EndsWith("/notesMaster", StringComparison.Ordinal) == true).Remove());
            Rewrite(archive, "ppt/presentation.xml", root => root.Elements().Where(element => element.Name.LocalName == "notesMasterIdLst").Remove());
            Rewrite(archive, "[Content_Types].xml", root => root.Elements().Where(element => ((string?)element.Attribute("PartName"))?.StartsWith("/ppt/notesMasters/", StringComparison.Ordinal) == true).Remove());
        }
        return output.ToArray();
    }

    private static void Rewrite(ZipArchive archive, string name, Action<XElement> change) {
        ZipArchiveEntry entry = archive.GetEntry(name)!;
        XElement root;
        using (Stream stream = entry.Open()) root = XElement.Load(stream);
        change(root);
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(root.ToString(SaveOptions.DisableFormatting));
    }
}
