using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class PowerPointFeatureReportCommentBoundsTests {
        [Fact]
        public void FeatureReportPreservesClassicCommentsOutsideBinaryBounds() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            presentation.AddClassicComment(slide,
                new PowerPointCommentAuthor("Reviewer", "R"), "Review");
            const int p = OfficeXmlNamespaces.PresentationML;
            var part = PowerPointPackageFixture.ClassicComments(slide);
            var comment = part.Root.Child(p, "cm");
            comment.Child(p, "text").SetInnerText(new string('x', 32001));
            part.MarkEdited();
            AssertPreserved(presentation);

            comment.Child(p, "text").SetInnerText("Review");
            comment.Child(p, "pos").SetInt64Attribute("x", (long)int.MaxValue + 1L);
            AssertPreserved(presentation);

            comment.Child(p, "pos").SetInt64Attribute("x", 0L);
            comment.Child(p, "pos").SetInt64Attribute("y", (long)int.MinValue - 1L);
            AssertPreserved(presentation);
        }

        [Fact]
        public void FeatureReportPreservesBinaryIncompatibleClassicAuthorIdentity() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            presentation.AddClassicComment(slide,
                new PowerPointCommentAuthor("Reviewer", "R"), "Review");
            const int p = OfficeXmlNamespaces.PresentationML;
            var part = PowerPointPackageFixture.ClassicAuthors(presentation);
            var author = part.Root.Child(p, "cmAuthor");
            author.SetAttribute("name", string.Empty);
            part.MarkEdited();
            AssertPreserved(presentation);

            author.SetAttribute("name", new string('n', 53));
            AssertPreserved(presentation);

            author.SetAttribute("name", "Reviewer");
            author.SetAttribute("initials", new string('i', 53));
            AssertPreserved(presentation);
        }

        [Fact]
        public void FeatureReportPreservesDuplicateClassicAuthorIdentity() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            presentation.AddClassicComment(slide,
                new PowerPointCommentAuthor("Alice", "A"), "First");
            presentation.AddClassicComment(slide,
                new PowerPointCommentAuthor("Bob", "B"), "Second");
            const int p = OfficeXmlNamespaces.PresentationML;
            var part = PowerPointPackageFixture.ClassicAuthors(presentation);
            var authors = part.Root.Children(p, "cmAuthor").ToList().OrderBy(author => author.UInt32Attribute("id")).ToArray();
            authors[1].SetAttribute("name", authors[0].Attribute("name"));
            authors[1].SetAttribute("initials", authors[0].Attribute("initials"));
            part.MarkEdited();

            AssertPreserved(presentation);
        }

        private static void AssertPreserved(
            PowerPointDocument presentation) {
            PowerPointFeatureReport report = presentation.InspectFeatures();
            PowerPointFeatureFinding comments = Assert.Single(
                report.FindFeatures("Comments"));
            Assert.Equal(OfficeFeatureSupportLevel.Preserved,
                comments.SupportLevel);
            Assert.Throws<InvalidOperationException>(() =>
                report.EnsureNoAdvancedFeatures());
        }
    }
}
