using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2010.PowerPoint;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointSectionsTests {
        [Fact]
        public void CanAddAndRenameSections() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                presentation.AddSlide();
                presentation.AddSlide();
                presentation.AddSlide();

                presentation.AddSection("Intro", startSlideIndex: 0);
                presentation.AddSection("Results", startSlideIndex: 2);
                Assert.True(presentation.RenameSection("Results", "Deep Dive"));

                var sections = presentation.GetSections();
                Assert.Contains(sections, s => s.Name == "Intro");
                Assert.Contains(sections, s => s.Name == "Deep Dive");

                PowerPointSectionInfo deepDive = sections.First(s => s.Name == "Deep Dive");
                Assert.Contains(2, deepDive.SlideIndices);
                Assert.False(presentation.IsSdkLoaded);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void SectionLookupUsesOnlyThePresentationSectionsExtension() {
            byte[] bytes;
            using (PowerPointDocument authored = PowerPointDocument.Create()) {
                authored.AddSlide();
                authored.AddSection("Real section", 0);
                Presentation root = authored.OpenXmlDocument.PresentationPart!.Presentation;
                var unrelated = new PresentationExtension {
                    Uri = "{F3EC6F12-A251-47E0-A79D-077002535716}"
                };
                unrelated.Append(new SectionList(new Section(new SectionSlideIdList(new SectionSlideIdListEntry { Id = 256U })) {
                    Id = "{B01E31F0-FF45-49CE-A1C5-44B7843073BA}",
                    Name = "Unrelated section"
                }));
                root.GetFirstChild<PresentationExtensionList>()!.PrependChild(unrelated);
                bytes = authored.ToBytes();
            }

            using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));
            Assert.Equal("Real section", Assert.Single(reopened.GetSections()).Name);
            Assert.False(reopened.RenameSection("Unrelated section", "Changed"));
            Assert.False(reopened.IsSdkLoaded);
        }

        [Fact]
        public void AddingASectionPreservesCommentsInTheSectionList() {
            using var fixture = PowerPointDocument.Create();
            fixture.AddSlide();
            fixture.AddSlide();
            fixture.AddSection("First", 0);
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(fixture.ToBytes()));
            const string main = "/ppt/presentation.xml";
            using var part = new MemoryStream(package.ReadPartBytes(main));
            XElement root = XElement.Load(part, LoadOptions.PreserveWhitespace);
            XNamespace section = "http://schemas.microsoft.com/office/powerpoint/2010/main";
            Assert.Single(root.Descendants(section + "sectionLst")).AddFirst(new XComment("section producer comment"));
            byte[] markup = System.Text.Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(main, markup, markup.Length);
            using var input = new MemoryStream();
            package.Save(input);

            using var subject = PowerPointDocument.Load(new MemoryStream(input.ToArray()));
            subject.AddSection("Second", 1);
            Assert.False(subject.IsSdkLoaded);
            Assert.Equal(new[] { "First", "Second" }, subject.GetSections().Select(item => item.Name));
            using var saved = OfficeOpcEditablePackage.Open(new MemoryStream(subject.ToBytes()));
            using var savedPart = new MemoryStream(saved.ReadPartBytes(main));
            XElement savedRoot = XElement.Load(savedPart);
            Assert.Contains(Assert.Single(savedRoot.Descendants(section + "sectionLst")).Nodes().OfType<XComment>(),
                comment => comment.Value == "section producer comment");
        }

        [Fact]
        public void SectionsStayConsistentAfterDuplicateAndRemove() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddTextBox("Intro 1");
                    presentation.AddSlide().AddTextBox("Intro 2");
                    presentation.AddSlide().AddTextBox("Results 1");
                    presentation.AddSlide().AddTextBox("Results 2");

                    presentation.AddSection("Intro", startSlideIndex: 0);
                    presentation.AddSection("Results", startSlideIndex: 2);

                    presentation.DuplicateSlide(2, insertAt: 3);
                    PowerPointSectionInfo results = presentation.GetSections().First(section => section.Name == "Results");
                    Assert.Contains(2, results.SlideIndices);
                    Assert.Contains(3, results.SlideIndices);

                    presentation.RemoveSlide(4);
                    presentation.Save();
                }

                using PresentationDocument document = PresentationDocument.Open(filePath, false);
                AssertSectionIdsMatchSlides(document);

                using PowerPointDocument reopened = PowerPointDocument.Load(filePath);
                PowerPointSectionInfo[] sections = reopened.GetSections().ToArray();
                Assert.Equal(new[] { "Intro", "Results" }, sections.Select(section => section.Name).ToArray());
                Assert.Equal(new[] { 2, 3 }, sections.Single(section => section.Name == "Results").SlideIndices.ToArray());
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RemovingFinalSlideClearsSectionMetadata(bool withOpaqueExtension) {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide();
                    presentation.AddSection("Intro", startSlideIndex: 0);
                    if (withOpaqueExtension) {
                        var extensions = presentation.PresentationPartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "extLst");
                        var opaque = extensions.Append(extensions.CreateElement(OfficeXmlNamespaces.PresentationML, "ext"));
                        opaque.SetAttribute("uri", "urn:fixture:opaque-section");
                        opaque.Append(opaque.CreateElement("http://schemas.microsoft.com/office/powerpoint/2010/main", "section", "p14"))
                            .SetAttribute("name", "Keep me");
                    }

                    presentation.RemoveSlide(0);

                    Assert.Empty(presentation.Slides);
                    Assert.Empty(presentation.GetSections());
                    if (!withOpaqueExtension) Assert.Empty(presentation.ValidateDocument());
                    presentation.Save();
                    Assert.False(presentation.IsSdkLoaded);
                }

                using PresentationDocument document = PresentationDocument.Open(filePath, false);
                using Stream stream = document.PresentationPart!.GetStream(FileMode.Open, FileAccess.Read);
                var root = XElement.Load(stream);
                XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
                XNamespace p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
                Assert.Empty(root.Descendants(p14 + "sectionLst"));
                if (withOpaqueExtension) {
                    XElement opaque = root.Descendants(p + "ext").Single(node => (string?)node.Attribute("uri") == "urn:fixture:opaque-section");
                    Assert.Equal("Keep me", (string?)opaque.Element(p14 + "section")?.Attribute("name"));
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void MovingSlideReordersSectionsByCurrentSlideOrder() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddTextBox("Intro");
                    presentation.AddSlide().AddTextBox("Middle");
                    presentation.AddSlide().AddTextBox("Results");

                    presentation.AddSection("Intro", startSlideIndex: 0);
                    presentation.AddSection("Results", startSlideIndex: 2);

                    presentation.MoveSlide(2, 0);
                    presentation.Save();
                }

                using PresentationDocument document = PresentationDocument.Open(filePath, false);
                AssertSectionIdsMatchSlides(document);

                using PowerPointDocument reopened = PowerPointDocument.Load(filePath);
                PowerPointSectionInfo[] sections = reopened.GetSections().ToArray();
                Assert.Equal(new[] { "Results", "Intro" }, sections.Select(section => section.Name).ToArray());
                Assert.Equal(new[] { 0 }, sections[0].SlideIndices.ToArray());
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void Sections_SaveAsSchemaValidAndKeepPowerPointSectionIds() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddTextBox("Intro");
                    presentation.AddSlide().AddTextBox("Results");
                    presentation.AddSection("Intro", startSlideIndex: 0);
                    presentation.Save();

                    Assert.Empty(presentation.ValidateDocument());
                }

                using PresentationDocument document = PresentationDocument.Open(filePath, false);
                OpenXmlValidator validator = new(FileFormatVersions.Microsoft365);
                List<ValidationErrorInfo> errors = validator.Validate(document).ToList();
                Assert.Empty(errors);

                Section section = document.PresentationPart!.Presentation
                    .GetFirstChild<PresentationExtensionList>()!
                    .Elements<PresentationExtension>()
                    .First(extension => extension.Uri?.Value == "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
                    .GetFirstChild<SectionList>()!
                    .Elements<Section>()
                    .Single();

                Assert.Matches(@"^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$",
                    section.Id?.Value ?? string.Empty);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        private static void AssertSectionIdsMatchSlides(PresentationDocument document) {
            SlideIdList slideIdList = document.PresentationPart!.Presentation.SlideIdList!;
            HashSet<uint> slideIds = slideIdList.Elements<SlideId>()
                .Select(slideId => slideId.Id?.Value ?? 0U)
                .ToHashSet();

            SectionList sectionList = document.PresentationPart.Presentation
                .GetFirstChild<PresentationExtensionList>()!
                .Elements<PresentationExtension>()
                .First(extension => extension.Uri?.Value == "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
                .GetFirstChild<SectionList>()!;

            uint[] sectionSlideIds = sectionList.Elements<Section>()
                .SelectMany(section => section.SectionSlideIdList?.Elements<SectionSlideIdListEntry>()
                    ?? Enumerable.Empty<SectionSlideIdListEntry>())
                .Select(entry => entry.Id?.Value ?? 0U)
                .ToArray();

            Assert.Equal(slideIds.Count, sectionSlideIds.Length);
            Assert.All(sectionSlideIds, id => Assert.Contains(id, slideIds));
            Assert.Equal(sectionSlideIds.Length, sectionSlideIds.Distinct().Count());
        }
    }
}
