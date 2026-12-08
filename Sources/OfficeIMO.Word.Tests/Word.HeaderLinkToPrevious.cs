using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void UnlinkingCopiesThePreviousHeaderAndLinkingRemovesTheSectionsOwn() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                document.AddParagraph("First section");
                document.Sections[0].PageSetup.Header.AddParagraph("Shared header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section");
                WordSection third = document.AddSection();
                third.AddParagraph("Third section");

                Assert.False(document.Sections[0].PageSetup.IsHeaderLinkedToPrevious(WordHeaderFooterType.Default));
                Assert.True(second.PageSetup.IsHeaderLinkedToPrevious(WordHeaderFooterType.Default));

                second.PageSetup.LinkHeaderToPrevious(WordHeaderFooterType.Default, linked: false);
                Assert.False(second.PageSetup.IsHeaderLinkedToPrevious(WordHeaderFooterType.Default));
                WordHeader own = second.PageSetup.GetHeader(WordHeaderFooterType.Default)!;
                Assert.Equal("Shared header", own.Paragraphs[0].Text);
                own.Paragraphs[0].Text = "Second header";
                Assert.Equal("Shared header", document.Sections[0].PageSetup.Header.Paragraphs[0].Text);

                second.PageSetup.LinkFooterToPrevious(WordHeaderFooterType.Default, linked: false);
                second.PageSetup.LinkFooterToPrevious(WordHeaderFooterType.Default);
                Assert.True(second.PageSetup.IsFooterLinkedToPrevious(WordHeaderFooterType.Default));
                Assert.Throws<InvalidOperationException>(() => document.Sections[0].PageSetup.LinkHeaderToPrevious(WordHeaderFooterType.Default));
                saved = document.ToBytes();
            }

            using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
                Assert.Equal("Second header", reloaded.Sections[1].PageSetup.GetHeader(WordHeaderFooterType.Default)!.Paragraphs[0].Text);
                Assert.True(reloaded.Sections[2].PageSetup.IsHeaderLinkedToPrevious(WordHeaderFooterType.Default));

                reloaded.Sections[1].PageSetup.LinkHeaderToPrevious(WordHeaderFooterType.Default);
                Assert.Null(reloaded.Sections[1].PageSetup.GetHeader(WordHeaderFooterType.Default));
                saved = reloaded.ToBytes();
            }

            using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
            MainDocumentPart main = package.MainDocumentPart!;
            HeaderPart header = Assert.Single(main.HeaderParts);
            Assert.Equal("Shared header", header.Header.InnerText);
            Assert.Single(main.FooterParts);
            Assert.Single(main.Document.Descendants<HeaderReference>());
        }
    }
}
