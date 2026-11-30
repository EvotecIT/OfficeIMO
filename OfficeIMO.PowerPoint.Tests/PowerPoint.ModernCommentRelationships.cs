using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using Xunit;
using P = DocumentFormat.OpenXml.Presentation;
using P188 = DocumentFormat.OpenXml.Office2021.PowerPoint.Comment;

namespace OfficeIMO.Tests {
    public class PowerPointModernCommentRelationshipTests {
        private const string CommentExtensionUri = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}";

        [Fact]
        public void ModernComments_SaveExplicitSlideReferenceAndPreserveOtherExtensions() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            OfficeXmlNode unrelated = AddProducerExtension(slide);
            byte[] metadata = unrelated.Tree!.WriteFragment(unrelated.Node);
            var author = new PowerPointCommentAuthor("Reviewer", "R");
            PowerPointModernComment first = presentation.AddModernComment(slide, author, "First");
            first.AddReply(author, "Reply");
            presentation.AddModernComment(slide, author, "Second");

            Assert.Equal(metadata, unrelated.Tree.WriteFragment(unrelated.Node));
            using var artifact = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptx })), false);
            SlidePart savedSlide = artifact.PresentationPart!.SlideParts.Single();
            AssertReference(savedSlide);
            AssertProducerExtension(savedSlide);
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2021).Validate(artifact));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RemovingLastModernCommentRemovesOnlyItsSlideReferenceAndAllowsRecreation(bool withOtherExtension) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer", "R");
            PowerPointModernComment first = presentation.AddModernComment(slide, author, "First");
            PowerPointModernComment second = presentation.AddModernComment(slide, author, "Second");
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode list = slide.PartRef.Root.Child(p, "extLst");
            OfficeXmlNode other = withOtherExtension ? AddProducerExtension(slide) : default;
            first.Remove();
            Assert.Single(presentation.GetModernComments(slide));
            Assert.Contains(list.Children(p, "ext").ToList(), extension => extension.Attribute("uri") == CommentExtensionUri);
            second.Remove();
            Assert.Empty(presentation.GetModernComments(slide));
            Assert.Empty(slide.PartRef.RelatedParts(PowerPointDocument.ModernReviewCommentsRelationship));
            list = slide.PartRef.Root.Child(p, "extLst");
            if (withOtherExtension) Assert.Equal(other, Assert.Single(list.Children(p, "ext").ToList()));
            else Assert.True(list.IsNone);
            presentation.AddModernComment(slide, author, "Recreated");
            using var artifact = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptx })), false);
            SlidePart savedSlide = artifact.PresentationPart!.SlideParts.Single();
            AssertReference(savedSlide);
            if (withOtherExtension) AssertProducerExtension(savedSlide);
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2021).Validate(artifact));
        }

        [Fact]
        public void AppendingToLoadedUnreferencedCommentPartRestoresItsSlideReference() {
            byte[] legacy;
            using (PowerPointDocument presentation = PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                presentation.AddModernComment(slide, new PowerPointCommentAuthor("Reviewer", "R"), "Legacy root");
                slide.SlidePart.Slide.SlideExtensionList?.Remove();
                legacy = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptx });
            }
            using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(legacy));
            PowerPointSlide target = reopened.Slides.Single();
            string original = target.PartRef.RelatedPart(PowerPointDocument.ModernReviewCommentsRelationship).Name;
            reopened.AddModernComment(target, new PowerPointCommentAuthor("Reviewer", "R"), "New root");
            Assert.Equal(original, target.PartRef.RelatedPart(PowerPointDocument.ModernReviewCommentsRelationship).Name);
            Assert.Equal(new[] { "Legacy root", "New root" }, reopened.GetModernComments(target).Select(comment => comment.Text));
            using var artifact = PresentationDocument.Open(new MemoryStream(reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptx })), false);
            AssertReference(artifact.PresentationPart!.SlideParts.Single());
        }

        [Fact]
        public void ImportUsesTheUnnumberedNameForTheFirstModernCommentPart() {
            using var fixture = PowerPointDocument.Create();
            PowerPointSlide slide = fixture.AddSlide();
            fixture.AddModernComment(slide, new PowerPointCommentAuthor("Reviewer", "R"), "Source comment");
            using var source = PowerPointDocument.Load(new MemoryStream(fixture.ToBytes(), writable: false));
            using var target = PowerPointDocument.Create();

            PowerPointSlide imported = target.ImportSlide(source, 0);
            byte[] bytes = target.ToBytes();

            Assert.Equal("Source comment", Assert.Single(target.GetModernComments(imported)).Text);
            Assert.False(target.IsSdkLoaded);
            using var saved = PresentationDocument.Open(new MemoryStream(bytes, writable: false), false);
            SlidePart savedSlide = Assert.Single(saved.PresentationPart!.SlideParts);
            Assert.Equal("/ppt/comments/modernComment.xml", CommentPart(savedSlide).Uri.OriginalString);
            AssertReference(savedSlide);
        }

        private const string ProducerExtensionUri = "{0159D55F-9220-4A30-8126-106DAFC44E36}";

        private static OfficeXmlNode AddProducerExtension(PowerPointSlide slide) {
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode root = slide.PartRef.Root;
            OfficeXmlNode list = root.Child(p, "extLst");
            if (list.IsNone) list = root.Append(root.CreateElement(p, "extLst"));
            OfficeXmlNode extension = list.Append(list.CreateElement(p, "ext"));
            extension.SetAttribute("uri", ProducerExtensionUri);
            extension.Append(extension.CreateElement("urn:producer", "producer", "e"));
            slide.PartRef.MarkEdited();
            return extension;
        }

        private static void AssertProducerExtension(SlidePart slide) {
            P.SlideExtension extension = Assert.Single(slide.Slide.SlideExtensionList!.Elements<P.SlideExtension>(),
                item => item.Uri?.Value == ProducerExtensionUri);
            OpenXmlElement producer = Assert.Single(extension.ChildElements);
            Assert.Equal("producer", producer.LocalName);
            Assert.Equal("urn:producer", producer.NamespaceUri);
        }

        private static PowerPointCommentPart CommentPart(SlidePart slide) => Assert.Single(slide.Parts
            .Select(pair => pair.OpenXmlPart).OfType<PowerPointCommentPart>());

        private static void AssertReference(SlidePart slide) {
            PowerPointCommentPart part = CommentPart(slide);
            P.SlideExtension extension = Assert.Single(slide.Slide.SlideExtensionList!
                .Elements<P.SlideExtension>(), item => item.Uri!.Value == CommentExtensionUri);
            P188.CommentRelationship reference = Assert.Single(extension.Elements<P188.CommentRelationship>());
            Assert.Equal(slide.GetIdOfPart(part), reference.Id!.Value);
            Assert.Same(part, slide.GetPartById(reference.Id!.Value!));
        }
    }
}
