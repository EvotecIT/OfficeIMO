using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointNotesInteractionTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LayoutRollbackRestoresSpeakerNotesAndTheirRelationships(bool hasNotes) {
        const string originalLink = "https://example.test/original-note";
        byte[] originalSound = CreateWave(1);
        using var fixture = PowerPointDocument.Create();
        PowerPointSlide first = fixture.AddSlide();
        if (hasNotes) {
            PowerPointTextRun original = first.Notes.SetParagraphs(new[] { "Original note" }).Single().Runs.Single();
            original.SetHyperlink(originalLink);
            using var audio = new MemoryStream(originalSound);
            original.SetClickSound(audio, "Original sound");
        }

        using var input = new MemoryStream();
        byte[] bytes = fixture.ToBytes();
        input.Write(bytes, 0, bytes.Length);
        if (!hasNotes) {
            input.Position = 0;
            using var native = PresentationDocument.Open(input, true);
            PresentationPart main = native.PresentationPart!;
            if (main.NotesMasterPart is { } master) main.DeletePart(master);
            main.Presentation!.NotesMasterIdList?.Remove();
        }

        using var subject = PowerPointDocument.Load(new MemoryStream(input.ToArray()));
        PowerPointSlide slide = Assert.Single(subject.Slides);
        Action rollback = slide.CaptureLayoutNotesRollback();
        if (hasNotes) slide.Notes.Paragraphs.Single().Runs.Single().ClearClickSound();
        PowerPointTextRun replacement = slide.Notes.SetParagraphs(new[] { "Discarded note" }).Single().Runs.Single();
        replacement.SetHyperlink("https://example.test/discarded-note");
        using (var audio = new MemoryStream(CreateWave(2))) replacement.SetClickSound(audio, "Discarded sound");

        rollback();

        using var saved = PresentationDocument.Open(new MemoryStream(subject.ToBytes()), false);
        PresentationPart presentation = saved.PresentationPart!;
        NotesSlidePart? notes = Assert.Single(presentation.SlideParts).NotesSlidePart;
        if (hasNotes) {
            Assert.NotNull(notes);
            Assert.Contains("Original note", notes.NotesSlide!.InnerText);
            Assert.Equal(originalLink, Assert.Single(notes.HyperlinkRelationships).Uri.AbsoluteUri);
            Assert.Single(notes.DataPartReferenceRelationships.OfType<AudioReferenceRelationship>());
            Assert.Single(saved.DataParts);
            Assert.Equal(originalSound, slide.Notes.Paragraphs.Single().Runs.Single().GetClickSoundBytes());
        } else {
            Assert.Null(notes);
            Assert.Null(presentation.NotesMasterPart);
            Assert.Null(presentation.Presentation!.NotesMasterIdList);
            Assert.Empty(saved.DataParts);
        }
        Assert.Empty(subject.ValidateWithSchema());
    }

    [Fact]
    public void NoteRunHyperlinkCleanupPreservesTheOwningSlideBacklink() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try {
            using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointSlide target = presentation.AddSlide();
                PowerPointTextRun run = slide.Notes.SetParagraphs(new[] { "Linked note" })
                    .Single().Runs.Single();
                PowerPointPartRef slidePart = slide.PartRef;
                PowerPointPartRef notesPart = slidePart.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);
                string backlinkId = Assert.Single(notesPart.RelatedPartsById(PowerPointPartRef.SlideRelationshipType)).Key;

                run.SetHyperlink(target);
                string internalRelationshipId = run.ReadFixtureRunProperties()!
                    .GetFirstChild<DocumentFormat.OpenXml.Drawing.HyperlinkOnClick>()!.Id!.Value!;
                Assert.True(notesPart.TryGetRelationship(internalRelationshipId, out PowerPointRelationship internalRelationship));
                Assert.Equal(PowerPointPartRef.HyperlinkRelationshipType, internalRelationship.Type);
                Assert.False(internalRelationship.IsExternal);
                Assert.Equal("#slide-2", run.Hyperlink!.ToString());
                Assert.Equal(backlinkId, notesPart.RelationshipIdOf(slidePart, PowerPointPartRef.SlideRelationshipType));

                run.SetHyperlink("https://example.test/note");
                Assert.Equal(slidePart, notesPart.RelatedPart(PowerPointPartRef.SlideRelationshipType));
                Assert.Equal(backlinkId, notesPart.RelationshipIdOf(slidePart, PowerPointPartRef.SlideRelationshipType));

                run.ClearHyperlink();
                Assert.Equal(slidePart, notesPart.RelatedPart(PowerPointPartRef.SlideRelationshipType));
                Assert.Equal(backlinkId, notesPart.RelationshipIdOf(slidePart, PowerPointPartRef.SlideRelationshipType));
                Assert.Empty(presentation.ValidateWithSchema());
                presentation.Save();
            }

            using PowerPointDocument reopened = PowerPointDocument.Load(path);
            PowerPointSlide actual = reopened.Slides[0];
            using var package = PresentationDocument.Open(path, false);
            SlidePart savedSlidePart = Assert.Single(package.PresentationPart!.SlideParts,
                part => part.Uri.OriginalString == actual.PartRef.Name);
            Assert.Same(savedSlidePart, savedSlidePart.NotesSlidePart!.SlidePart);
            Assert.Equal("Linked note", actual.Notes.Paragraphs.Single().Text);
            Assert.Empty(reopened.ValidateWithSchema());
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void NoteRunSoundsUseNotesPartRelationshipsAndRoundTrip() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        byte[] clickBytes = CreateWave(1);
        byte[] mouseOverBytes = CreateWave(2);
        try {
            using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTextRun run = slide.Notes.SetParagraphs(new[] { "Sounded note" })
                    .Single().Runs.Single();
                using (var click = new MemoryStream(clickBytes, writable: false)) {
                    run.SetClickSound(click, "Click note sound");
                }
                using (var mouseOver = new MemoryStream(mouseOverBytes, writable: false)) {
                    run.SetMouseOverSound(mouseOver, "Mouse-over note sound");
                }

                using var authored = PowerPointPackageFixture.Open(presentation);
                SlidePart slidePart = authored.PresentationPart!.SlideParts.Single();
                NotesSlidePart notesPart = slidePart.NotesSlidePart!;
                Assert.Equal(clickBytes, run.GetClickSoundBytes());
                Assert.Equal(mouseOverBytes, run.GetMouseOverSoundBytes());
                Assert.Equal(2, notesPart.DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>().Count());
                Assert.Empty(slidePart.DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>());
                presentation.Save();
            }

            using (PowerPointDocument reopened = PowerPointDocument.Load(path)) {
                PowerPointSlide slide = reopened.Slides.Single();
                PowerPointParagraph paragraph = slide.Notes.Paragraphs.Single();
                PowerPointTextRun run = paragraph.Runs.Single();
                Assert.Equal(clickBytes, run.GetClickSoundBytes());
                Assert.Equal(mouseOverBytes, run.GetMouseOverSoundBytes());

                paragraph.Text = "Replacement";

                using var cleared = PowerPointPackageFixture.Open(reopened);
                Assert.Empty(cleared.PresentationPart!.SlideParts.Single().NotesSlidePart!
                    .DataPartReferenceRelationships.OfType<AudioReferenceRelationship>());
                Assert.Empty(cleared.DataParts);
                reopened.Save();
            }

            using PresentationDocument package = PresentationDocument.Open(path, false);
            NotesSlidePart savedNotes = package.PresentationPart!.SlideParts.Single()
                .NotesSlidePart!;
            Assert.Empty(savedNotes.DataPartReferenceRelationships
                .OfType<AudioReferenceRelationship>());
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CopyingSlidesPreservesSpeakerNotesClickSounds(bool export) {
        byte[] wave = CreateWave(3);
        using var source = PowerPointDocument.Create();
        PowerPointTextRun run = source.AddSlide().Notes.SetParagraphs(new[] { "Sounded note" }).Single().Runs.Single();
        using (var audio = new MemoryStream(wave, writable: false)) run.SetClickSound(audio, "Note sound");

        using var output = new MemoryStream();
        if (export) {
            source.ExportSlide(0, output);
        } else {
            using var destination = PowerPointDocument.Create();
            destination.ImportSlide(source, 0);
            destination.Save(output);
        }

        output.Position = 0;
        using var reopened = PowerPointDocument.Load(output);
        PowerPointSlide copiedSlide = Assert.Single(reopened.Slides);
        PowerPointParagraph copiedParagraph = Assert.Single(copiedSlide.Notes.Paragraphs);
        PowerPointTextRun copiedRun = Assert.Single(copiedParagraph.Runs);
        Assert.Equal("Sounded note", copiedRun.Text);
        Assert.Equal(wave, copiedRun.GetClickSoundBytes());
    }

    private static byte[] CreateWave(byte marker) => new byte[] {
        0x52, 0x49, 0x46, 0x46, 0x24, 0x00, 0x00, 0x00,
        0x57, 0x41, 0x56, 0x45, 0x66, 0x6D, 0x74, 0x20,
        0x10, 0x00, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00,
        0x40, 0x1F, 0x00, 0x00, 0x40, 0x1F, 0x00, 0x00,
        0x01, 0x00, 0x08, 0x00, 0x64, 0x61, 0x74, 0x61,
        0x01, 0x00, 0x00, 0x00, marker
    };
}
