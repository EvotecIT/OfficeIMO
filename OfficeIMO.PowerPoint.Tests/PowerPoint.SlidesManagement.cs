using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public class PowerPointSlidesManagement {
        [Fact]
        public void CanRemoveSlide() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                presentation.AddSlide().AddTextBox("Slide 1");
                presentation.AddSlide().AddTextBox("Slide 2");
                presentation.AddSlide().AddTextBox("Slide 3");

                presentation.RemoveSlide(1);

                Assert.Equal(2, presentation.Slides.Count);
                Assert.Equal("Slide 1", presentation.Slides[0].TextBoxes.First().Text);
                Assert.Equal("Slide 3", presentation.Slides[1].TextBoxes.First().Text);

                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                Assert.Equal(2, presentation.Slides.Count);
                Assert.Equal("Slide 1", presentation.Slides[0].TextBoxes.First().Text);
                Assert.Equal("Slide 3", presentation.Slides[1].TextBoxes.First().Text);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void RemoveSlide_CleansInboundInternalHyperlinks() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide source = presentation.AddSlide();
            PowerPointTextRun run = source.AddTextBox("Open target")
                .Paragraphs.Single().Runs.Single();
            PowerPointSlide target = presentation.AddSlide();
            target.AddTextBox("Removed target content");
            run.SetHyperlink(target, "Target slide");
            Assert.Equal(target.PartRef, source.PartRef.RelatedPart(PowerPointPartRef.SlideRelationshipType));

            presentation.RemoveSlide(1);

            Assert.Single(presentation.Slides);
            Assert.Empty(source.PartRef.RelatedParts(PowerPointPartRef.SlideRelationshipType));
            Assert.Empty(source.PartRef.Root.Descendants(OfficeXmlNamespaces.DrawingML, "hlinkClick"));
            Assert.Empty(presentation.ValidateDocument());
            byte[] bytes = presentation.ToBytes();
            using var stream = new MemoryStream(bytes, writable: false);
            using PresentationDocument document =
                PresentationDocument.Open(stream, false);
            SlidePart remaining = Assert.Single(document.PresentationPart!
                .SlideParts);
            Assert.DoesNotContain(remaining.Parts,
                pair => pair.OpenXmlPart is SlidePart);
            Assert.Empty(remaining.Slide
                .Descendants<A.HyperlinkOnClick>());
        }

        [Fact]
        public void RemovingSlidesDownToOneKeepsPresentationValid() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                presentation.AddSlide().AddTextBox("Slide 1");
                presentation.AddSlide().AddTextBox("Slide 2");
                presentation.AddSlide().AddTextBox("Slide 3");

                presentation.RemoveSlide(2);
                presentation.RemoveSlide(1);

                Assert.Single(presentation.Slides);
                Assert.True(presentation.DocumentIsValid);

                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                Assert.Single(presentation.Slides);
                Assert.True(presentation.DocumentIsValid);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void CanMoveSlide() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                presentation.AddSlide().AddTextBox("Slide 1");
                presentation.AddSlide().AddTextBox("Slide 2");
                presentation.AddSlide().AddTextBox("Slide 3");

                presentation.MoveSlide(0, 2);

                Assert.Equal("Slide 2", presentation.Slides[0].TextBoxes.First().Text);
                Assert.Equal("Slide 3", presentation.Slides[1].TextBoxes.First().Text);
                Assert.Equal("Slide 1", presentation.Slides[2].TextBoxes.First().Text);

                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                Assert.Equal(3, presentation.Slides.Count);
                Assert.Equal("Slide 2", presentation.Slides[0].TextBoxes.First().Text);
                Assert.Equal("Slide 3", presentation.Slides[1].TextBoxes.First().Text);
                Assert.Equal("Slide 1", presentation.Slides[2].TextBoxes.First().Text);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void RemovingInvalidSlideThrows() {
            using PowerPointDocument presentation = PowerPointDocument.Create(Path.GetTempFileName());
            Assert.Throws<ArgumentOutOfRangeException>(() => presentation.RemoveSlide(0));
        }

        [Fact]
        public void RemovingLastSlideLeavesAValidEmptyPresentation() {
            using PowerPointDocument presentation = PowerPointDocument.Create(Path.GetTempFileName());
            presentation.AddSlide();

            presentation.RemoveSlide(0);

            Assert.Empty(presentation.Slides);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void MovingInvalidSlideThrows() {
            using PowerPointDocument presentation = PowerPointDocument.Create(Path.GetTempFileName());
            presentation.AddSlide();
            Assert.Throws<ArgumentOutOfRangeException>(() => presentation.MoveSlide(0, 1));
            Assert.Throws<ArgumentOutOfRangeException>(() => presentation.MoveSlide(1, 0));
        }

        [Fact]
        public void CanDuplicateSlide() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                PowerPointSlide source = presentation.AddSlide();
                source.AddTextBox("Source slide");
                source.AddImage(imagePath);
                source.Notes.Text = "Speaker notes";
                source.Hidden = true;

                PowerPointSlide duplicate = presentation.DuplicateSlide(0);

                Assert.Equal(2, presentation.Slides.Count);
                Assert.Equal("Source slide", duplicate.TextBoxes.First().Text);
                Assert.Single(duplicate.Images);
                Assert.True(duplicate.Hidden);
                Assert.Equal("Speaker notes", duplicate.Notes.Text);

                presentation.Save();
                Assert.Empty(presentation.ValidateDocument());
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                Assert.Equal(2, presentation.Slides.Count);
                Assert.True(presentation.Slides[1].Hidden);
                Assert.Equal("Source slide", presentation.Slides[1].TextBoxes.First().Text);
                Assert.Equal("Speaker notes", presentation.Slides[1].Notes.Text);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void DuplicatingAnUntouchedLoadedSlideSharesMediaAndKeepsItWhenTheSourceIsRemoved() {
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
            byte[] imageBytes = File.ReadAllBytes(imagePath);
            byte[] deck;
            using (PowerPointDocument presentation = PowerPointDocument.Create()) {
                PowerPointSlide source = presentation.AddSlide();
                source.AddTextBox("Source slide");
                source.AddImage(imagePath);
                source.Hidden = true;
                deck = presentation.ToBytes();
            }

            byte[] saved;
            using (var input = new MemoryStream(deck, writable: false))
            using (PowerPointDocument presentation = PowerPointDocument.Load(input)) {
                PowerPointSlide duplicate = presentation.DuplicateSlide(0);
                Assert.True(duplicate.Hidden);
                const string imageType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image";
                Assert.Equal(presentation.Slides[0].PartRef.RelatedPart(imageType), duplicate.PartRef.RelatedPart(imageType));

                presentation.RemoveSlide(0);
                saved = presentation.ToBytes();
            }

            using var output = new MemoryStream(saved, writable: false);
            using PresentationDocument package = PresentationDocument.Open(output, false);
            SlidePart remaining = package.PresentationPart!.SlideParts.Single();
            Assert.Equal("Source slide", remaining.Slide!.Descendants<A.Text>().First().Text);
            Assert.False(remaining.Slide.Show?.Value ?? true);
            using Stream image = remaining.ImageParts.Single().GetStream();
            using var copy = new MemoryStream();
            image.CopyTo(copy);
            Assert.Equal(imageBytes, copy.ToArray());
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        [Fact]
        public void CanDuplicateSlideWithChart() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                PowerPointSlide source = presentation.AddSlide();
                source.AddChart();

                presentation.DuplicateSlide(0);
                Assert.Equal(2, presentation.Slides.Count);
                Assert.Single(presentation.Slides[0].Charts);
                Assert.Single(presentation.Slides[1].Charts);

                Assert.False(presentation.IsSdkLoaded);
                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                Assert.Equal(2, presentation.Slides.Count);
                Assert.Single(presentation.Slides[0].Charts);
                Assert.Single(presentation.Slides[1].Charts);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void CanImportSlideFromAnotherPresentation() {
            string sourcePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string targetPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");

            using (PowerPointDocument source = PowerPointDocument.Create(sourcePath)) {
                PowerPointSlide sourceSlide = source.AddSlide();
                sourceSlide.AddTextBox("Imported slide");
                sourceSlide.AddImage(imagePath);
                sourceSlide.Notes.Text = "Imported notes";
                sourceSlide.Hidden = true;
                source.Save();

                using (PowerPointDocument target = PowerPointDocument.Create(targetPath)) {
                    PowerPointSlide imported = target.ImportSlide(source, 0);

                    Assert.Single(target.Slides);
                    Assert.Equal("Imported slide", imported.TextBoxes.First().Text);
                    Assert.Single(imported.Images);
                    Assert.True(imported.Hidden);
                    Assert.Equal("Imported notes", imported.Notes.Text);

                    target.Save();
                    Assert.False(source.IsSdkLoaded);
                    Assert.False(target.IsSdkLoaded);
                    Assert.Empty(source.ValidateDocument());
                    Assert.Empty(target.ValidateDocument());
                }
            }

            using (PowerPointDocument target = PowerPointDocument.Load(targetPath)) {
                Assert.Single(target.Slides);
                Assert.Equal("Imported slide", target.Slides[0].TextBoxes.First().Text);
                Assert.Single(target.Slides[0].Images);
                Assert.True(target.Slides[0].Hidden);
                Assert.Equal("Imported notes", target.Slides[0].Notes.Text);
            }

            File.Delete(sourcePath);
            File.Delete(targetPath);
        }

        [Fact]
        public void ImportPlacesLinkedSlidesInTheNearestSectionAndSavesTheirOrder() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide first = source.AddSlide();
            PowerPointSlide next = source.AddSlide();
            first.AddTextBox("First imported slide").Paragraphs.Single().Runs.Single().SetHyperlink(next);
            next.AddTextBox("Linked slide");
            using var target = PowerPointDocument.Create();
            target.AddSlide().AddTitle("Leading");
            target.AddSlide().AddTitle("Trailing");
            target.AddSection("First", 0);
            target.AddSection("Second", 1);

            target.ImportSlide(source, 0, 1);
            byte[] saved = target.ToBytes();

            Assert.False(source.IsSdkLoaded);
            Assert.False(target.IsSdkLoaded);
            using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
            Assert.Collection(reopened.GetSections(),
                section => {
                    Assert.Equal("First", section.Name);
                    Assert.Equal(new[] { 0, 1, 2 }, section.SlideIndices);
                },
                section => {
                    Assert.Equal("Second", section.Name);
                    Assert.Equal(new[] { 3 }, section.SlideIndices);
                });
            Assert.Equal("First imported slide", Assert.Single(reopened.Slides[1].TextBoxes).Text);
            Assert.Equal("Linked slide", Assert.Single(reopened.Slides[2].TextBoxes).Text);
        }

        [Fact]
        public void ImportingAnUnmatchedLayoutCarriesItsMasterAndTheme() {
            using var source = PowerPointDocument.Create();
            PowerPointSlideLayout layout = source.SlideMasters[0].AddLayout("Imported package layout");
            layout.AddPlaceholder(PowerPointPlaceholderType.Title,
                new PowerPointLayoutBox(OfficeLength.Points(30), OfficeLength.Points(15), OfficeLength.Points(640), OfficeLength.Points(40)));
            var authored = source.AddSlide(layout);
            authored.AddTextBox("Imported text").BindToPlaceholder(PowerPointPlaceholderType.Title);
            using var destination = PowerPointDocument.Create();

            PowerPointSlide imported = destination.ImportSlide(source, 0);
            byte[] saved = destination.ToBytes();

            Assert.False(source.IsSdkLoaded);
            Assert.False(destination.IsSdkLoaded);
            Assert.Equal("Imported package layout", imported.SlideLayoutName);
            using var package = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
            SlidePart slide = Assert.Single(package.PresentationPart!.SlideParts);
            SlideMasterPart master = slide.SlideLayoutPart!.SlideMasterPart!;
            Assert.NotNull(master.ThemePart);
            Assert.Equal(2, package.PresentationPart.SlideMasterParts.Count());
            Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365).Validate(package));
        }

        [Fact]
        public void CanImportSlideFromReadOnlyPresentation() {
            string sourcePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string targetPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument source = PowerPointDocument.Create(sourcePath)) {
                    PowerPointSlide sourceSlide = source.AddSlide();
                    sourceSlide.AddTextBox("Read-only source");
                    sourceSlide.AddChart();
                    sourceSlide.Notes.Text = "Read-only notes";
                    sourceSlide.Hidden = true;
                    source.Save();
                }

                using (PowerPointDocument source = PowerPointDocument.Load(sourcePath,
                           new PowerPointLoadOptions {
                               AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly,
                               PersistenceMode = OfficeIMO.DocumentPersistenceMode.Explicit
                           }))
                using (PowerPointDocument target = PowerPointDocument.Create(targetPath)) {
                    PowerPointChart chart = Assert.Single(source.Slides[0].Charts);
                    CBooleanView corners = new CChartSpaceView(chart.ChartSpaceNode).GetOrAddRoundedCorners();
                    corners.Val = true;
                    chart.MarkChartEdited();
                    PowerPointSlide imported = target.ImportSlide(source, 0);

                    Assert.Equal("Read-only source", imported.TextBoxes.Single().Text);
                    Assert.Equal("Read-only notes", imported.Notes.Text);
                    Assert.True(imported.Hidden);
                    Assert.True(target.OpenXmlDocument.PresentationPart!
                        .SlideParts.Single().ChartParts.Single()
                        .ChartSpace!.RoundedCorners!.Val!.Value);
                    target.Save();
                    Assert.Empty(target.ValidateDocument());
                }

                using (PowerPointDocument target = PowerPointDocument.Load(targetPath)) {
                    Assert.Equal("Read-only source", target.Slides[0].TextBoxes.Single().Text);
                    Assert.Equal("Read-only notes", target.Slides[0].Notes.Text);
                    Assert.True(target.Slides[0].Hidden);
                    Assert.True(target.OpenXmlDocument.PresentationPart!
                        .SlideParts.Single().ChartParts.Single()
                        .ChartSpace!.RoundedCorners!.Val!.Value);
                }
            } finally {
                if (File.Exists(sourcePath)) File.Delete(sourcePath);
                if (File.Exists(targetPath)) File.Delete(targetPath);
            }
        }

        [Fact]
        public void HiddenSlideUsesSlideShowAttributeAndValidates() {
            string filePath = CreateTempFilePath(".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddTextBox("Visible slide");
                    PowerPointSlide hiddenSlide = presentation.AddSlide();
                    hiddenSlide.AddTextBox("Hidden slide");
                    hiddenSlide.Hide();

                    presentation.Save();
                    Assert.Empty(presentation.ValidateDocument());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    OpenXmlValidator validator = new();
                    Assert.Empty(validator.Validate(document));

                    PresentationPart presentationPart = document.PresentationPart!;
                    SlideId hiddenSlideId = presentationPart.Presentation!.SlideIdList!.Elements<SlideId>().Last();
                    Assert.DoesNotContain(hiddenSlideId.GetAttributes(),
                        attribute => attribute.LocalName == "show" && string.IsNullOrEmpty(attribute.NamespaceUri));

                    SlidePart hiddenSlidePart = (SlidePart)presentationPart.GetPartById(hiddenSlideId.RelationshipId!);
                    Assert.False(hiddenSlidePart.Slide!.Show!.Value);
                }

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                    Assert.False(presentation.Slides[0].Hidden);
                    Assert.True(presentation.Slides[1].Hidden);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ImportSlidesMoveLegacyVisibilityToTheSlideRoot() {
            using var initial = PowerPointDocument.Create();
            initial.AddSlide();
            initial.AddSlide();
            using var input = new MemoryStream();
            initial.Save(input);
            input.Position = 0;
            using (PresentationDocument fixture = PresentationDocument.Open(input, true)) {
                PresentationPart main = fixture.PresentationPart!;
                SlideId[] entries = main.Presentation!.SlideIdList!.Elements<SlideId>().ToArray();
                foreach (SlideId entry in entries) entry.SetAttribute(new("show", string.Empty, "0"));
                ((SlidePart)main.GetPartById(entries[1].RelationshipId!)).Slide!.Show = true;
            }
            input.Position = 0;
            using var source = PowerPointDocument.Load(input);
            using var target = PowerPointDocument.Create();

            IReadOnlyList<PowerPointSlide> imported = target.ImportSlides(source, new[] { 0, 1 });

            Assert.True(imported[0].Hidden);
            Assert.False(imported[1].Hidden);
            Assert.False(source.IsSdkLoaded);
            Assert.False(target.IsSdkLoaded);
            using var saved = PresentationDocument.Open(new MemoryStream(target.ToBytes()), false);
            PresentationPart presentation = saved.PresentationPart!;
            SlideId[] ids = presentation.Presentation!.SlideIdList!.Elements<SlideId>().ToArray();
            Assert.All(ids, id => Assert.DoesNotContain(id.GetAttributes(), attribute => attribute.LocalName == "show"));
            Assert.False(((SlidePart)presentation.GetPartById(ids[0].RelationshipId!)).Slide!.Show!.Value);
            Assert.Null(((SlidePart)presentation.GetPartById(ids[1].RelationshipId!)).Slide!.Show);
            Assert.Empty(new OpenXmlValidator().Validate(saved));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ImportSlidesCreateOneMissingNotesMaster(bool removePresentationTheme) {
            using var source = PowerPointDocument.Create();
            source.AddSlide().Notes.Text = "First note";
            source.AddSlide().Notes.Text = "Second note";
            using var blank = PowerPointDocument.Create();
            using var input = new MemoryStream();
            blank.Save(input);
            input.Position = 0;
            using (PresentationDocument package = PresentationDocument.Open(input, true)) {
                PresentationPart main = package.PresentationPart!;
                if (main.NotesMasterPart is { } master) main.DeletePart(master);
                main.Presentation!.NotesMasterIdList?.Remove();
                if (removePresentationTheme) main.DeletePart(main.ThemePart!);
            }
            input.Position = 0;
            using var target = PowerPointDocument.Load(input);
            PowerPointSlide[] slides = target.ImportSlides(source, new[] { 0, 1 }).ToArray();

            Assert.Equal(new[] { "First note", "Second note" }, slides.Select(slide => slide.Notes.Text));
            Assert.False(target.IsSdkLoaded);
            Assert.False(source.IsSdkLoaded);
            using var saved = PresentationDocument.Open(new MemoryStream(target.ToBytes()), false);
            PresentationPart presentation = saved.PresentationPart!;
            NotesMasterPart notesMaster = Assert.IsType<NotesMasterPart>(presentation.NotesMasterPart);
            Assert.NotNull(presentation.ThemePart);
            Assert.NotNull(notesMaster.ThemePart);
            Assert.Equal(presentation.GetIdOfPart(notesMaster),
                Assert.Single(presentation.Presentation!.NotesMasterIdList!.Elements<NotesMasterId>())
                    .GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Value);
            Assert.All(presentation.SlideParts, part => Assert.Same(notesMaster, part.NotesSlidePart!.NotesMasterPart));
            Assert.Empty(new OpenXmlValidator().Validate(saved));
        }

        [Fact]
        public void ImportSlidesPreserveUserDefinedTagParts() {
            using var original = PowerPointDocument.Create();
            original.AddSlide().AddTextBox("First tagged slide");
            original.AddSlide().AddTextBox("Second tagged slide");
            using var input = new MemoryStream();
            original.Save(input);
            input.Position = 0;
            const string relationship = "rIdProducerTags";
            byte[][] storedTags = { CreateTags("one"), CreateTags("two") };
            using (PresentationDocument fixture = PresentationDocument.Open(input, true)) {
                SlidePart[] slides = fixture.PresentationPart!.SlideParts.ToArray();
                for (int index = 0; index < slides.Length; index++) {
                    UserDefinedTagsPart tag = slides[index].AddNewPart<UserDefinedTagsPart>(relationship);
                    using var markup = new MemoryStream(storedTags[index], writable: false);
                    tag.FeedData(markup);
                }
            }
            input.Position = 0;
            using var source = PowerPointDocument.Load(input);
            using var target = PowerPointDocument.Create();

            target.ImportSlides(source, new[] { 0, 1 });

            Assert.False(target.IsSdkLoaded);
            Assert.False(source.IsSdkLoaded);
            using var saved = PresentationDocument.Open(new MemoryStream(target.ToBytes()), false);
            SlidePart[] imported = saved.PresentationPart!.SlideParts.ToArray();
            Assert.Equal(2, imported.Length);
            for (int index = 0; index < imported.Length; index++) {
                UserDefinedTagsPart tags = Assert.IsType<UserDefinedTagsPart>(imported[index].GetPartById(relationship));
                Assert.Equal($"/ppt/slides/tags/tag{index + 1}.xml", tags.Uri.OriginalString);
                using Stream reader = tags.GetStream();
                using var content = new MemoryStream();
                reader.CopyTo(content);
                Assert.Equal(storedTags[index], content.ToArray());
            }

            static byte[] CreateTags(string value) => System.Text.Encoding.UTF8.GetBytes(
                "<p:tagLst xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main'>" +
                $"<p:tag name='Origin' val='{value}'/></p:tagLst>");
        }

        [Fact]
        public void ImportSlide_PreservesRichNotesMarkup() {
            string sourcePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string targetPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument source = PowerPointDocument.Create(sourcePath)) {
                    PowerPointSlide sourceSlide = source.AddSlide();
                    sourceSlide.AddTextBox("Imported slide");
                    sourceSlide.Notes.Text = "Imported notes";
                    source.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(sourcePath, true)) {
                    NotesSlidePart notesPart = document.PresentationPart!.SlideParts.Single().NotesSlidePart!;
                    ShapeTree shapeTree = notesPart.NotesSlide!.CommonSlideData!.ShapeTree!;
                    shapeTree.Append(new Shape(
                        new NonVisualShapeProperties(
                            new NonVisualDrawingProperties { Id = 99U, Name = "Custom Notes Shape" },
                            new NonVisualShapeDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties()),
                        new ShapeProperties(),
                        new TextBody(
                            new A.BodyProperties(),
                            new A.ListStyle(),
                            new A.Paragraph(new A.Run(new A.Text("Extra notes shape"))))));
                    notesPart.NotesSlide.Save();
                }

                using (PowerPointDocument source = PowerPointDocument.Load(sourcePath))
                using (PowerPointDocument target = PowerPointDocument.Create(targetPath)) {
                    PowerPointSlide imported = target.ImportSlide(source, 0);

                    Assert.Equal("Imported notes", imported.Notes.Text);
                    target.Save();
                    Assert.Empty(target.ValidateDocument());
                }

                using (PresentationDocument document = PresentationDocument.Open(targetPath, false)) {
                    OpenXmlValidator validator = new();
                    Assert.Empty(validator.Validate(document));

                    NotesSlidePart notesPart = document.PresentationPart!.SlideParts.Single().NotesSlidePart!;
                    Shape[] shapes = notesPart.NotesSlide!.CommonSlideData!.ShapeTree!.Elements<Shape>().ToArray();
                    Assert.Contains(shapes, shape =>
                        shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "Custom Notes Shape");
                    Assert.Contains("Extra notes shape", notesPart.NotesSlide.OuterXml, StringComparison.Ordinal);
                }
            } finally {
                if (File.Exists(sourcePath)) {
                    File.Delete(sourcePath);
                }

                if (File.Exists(targetPath)) {
                    File.Delete(targetPath);
                }
            }
        }

        private static string CreateTempFilePath(string extension) {
            string path = Path.GetTempFileName();
            File.Delete(path);
            return Path.ChangeExtension(path, extension);
        }
    }
}
