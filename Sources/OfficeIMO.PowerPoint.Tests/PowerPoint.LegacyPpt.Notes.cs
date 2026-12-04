using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptNotesTests {
        private static string FixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "BasicPowerPoint.ppt");

        [Fact]
        public void BinaryImport_ResolvesNotesIdThroughNotesDirectory() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(FixturePath);
            LegacyPptSlide[] slidesWithNotes = legacy.Slides
                .Where(slide => slide.NotesId != 0)
                .ToArray();

            Assert.NotEmpty(slidesWithNotes);
            Assert.All(slidesWithNotes, slide => {
                LegacyPptNotesPage page = Assert.IsType<LegacyPptNotesPage>(slide.NotesPage);
                Assert.Equal(slide.NotesId, page.NotesId);
                Assert.Equal(slide.SlideId, page.SlideId);
                Assert.NotEqual(0U, page.PersistId);
                Assert.NotEmpty(page.Shapes);
                Assert.Equal(page.Text, slide.NotesText);
            });
            LegacyPptImportReport report = legacy.CreateImportReport();
            Assert.Equal(slidesWithNotes.Length, report.NotesSlideCount);
            Assert.Equal(slidesWithNotes.Sum(slide => slide.NotesPage!.Shapes.Count),
                report.NotesPageShapeCount);
        }

        [Fact]
        public void NativeWriter_AuthorsAndProjectsEditableSpeakerNotes() {
            const string expected = "First note line\nSecond note line";
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide();
                slide.Notes.Text = expected;
                HideMasterShapes(slide);

                Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
                Assert.DoesNotContain(source.AnalyzeLegacyPptWrite().Findings,
                    finding => finding.Code == "PPT-WRITE-NOTES");
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptSlide binarySlide = Assert.Single(legacy.Slides);
            LegacyPptNotesPage page = Assert.IsType<LegacyPptNotesPage>(
                binarySlide.NotesPage);
            Assert.Equal(256U, binarySlide.NotesId);
            Assert.Equal(15U, page.PersistId);
            Assert.Equal(binarySlide.SlideId, page.SlideId);
            Assert.Equal(expected, Normalize(page.Text));
            Assert.False(page.FollowsMasterObjects);
            Assert.Contains(page.Shapes,
                shape => shape.PlaceholderKind == LegacyPptPlaceholderKind.NotesBody);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            Assert.Equal(expected, Normalize(projected.Slides[0].Notes.Text));
            Assert.False(NotesPart(projected.Slides[0]).Root.BooleanAttribute("showMasterSp"));
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void ImportedBinaryNotesEdit_AppendsPreservingIncrementalRecord() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide();
                slide.Notes.Text = "Original speaker note";
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                imported.Slides[0].Notes.Text =
                    "Updated speaker note with a longer body";
                HideMasterShapes(imported.Slides[0]);
                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            Assert.Equal("Updated speaker note with a longer body",
                saved.Slides[0].NotesText);
            Assert.False(saved.Slides[0].NotesPage!.FollowsMasterObjects);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes,
                writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            Assert.False(NotesPart(reopened.Slides[0]).Root.BooleanAttribute("showMasterSp"));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        private static string Normalize(string value) => (value ?? string.Empty)
            .Replace("\r\n", "\n")
            .Replace('\r', '\n');

        private static PowerPointPartRef NotesPart(PowerPointSlide slide) =>
            slide.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);

        private static void HideMasterShapes(PowerPointSlide slide) {
            PowerPointPartRef part = NotesPart(slide);
            part.Root.SetBooleanAttribute("showMasterSp", false);
            part.MarkEdited();
        }

    }
}
