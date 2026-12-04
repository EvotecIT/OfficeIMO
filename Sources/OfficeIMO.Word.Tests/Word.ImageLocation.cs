using HeaderFooterValues = DocumentFormat.OpenXml.Wordprocessing.HeaderFooterValues;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_ImageLocation_Document() {
            var filePath = Path.Combine(_directoryWithFiles, "ImageLocationDocument.docx");
            using var document = WordDocument.Create(filePath);

            var paragraph = document.AddParagraph();
            paragraph.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));

            var mainPart = WordPartXml.MainPart(document);

            Assert.Single(LocatedImageParts(mainPart));
            Assert.Empty(mainPart.Parts(WordPackageView.HeaderRelationshipType).SelectMany(LocatedImageParts));
            Assert.Empty(mainPart.Parts(WordPackageView.FooterRelationshipType).SelectMany(LocatedImageParts));

            document.Save();
        }

        [Fact]
        public void Test_ImageLocation_Header() {
            var filePath = Path.Combine(_directoryWithFiles, "ImageLocationHeader.docx");
            using var document = WordDocument.Create(filePath);
            _ = document.PageSetup.Header;

            var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            var defaultFooter = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            var paragraph = defaultHeader.AddParagraph();
            paragraph.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));

            var mainPart = WordPartXml.MainPart(document);
            var headerPart = mainPart.Parts(WordPackageView.HeaderRelationshipType).First();

            Assert.Single(LocatedImageParts(headerPart));
            Assert.Empty(LocatedImageParts(mainPart));
            Assert.Empty(defaultFooter.Images);
            Assert.Empty(LocatedImageParts(mainPart.Parts(WordPackageView.FooterRelationshipType).First()));

            document.Save();
        }

        [Fact]
        public void Test_ImageLocation_Footer() {
            var filePath = Path.Combine(_directoryWithFiles, "ImageLocationFooter.docx");
            using var document = WordDocument.Create(filePath);
            _ = document.PageSetup.Header;

            var defaultFooter = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            var paragraph = defaultFooter.AddParagraph();
            paragraph.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));

            var mainPart = WordPartXml.MainPart(document);
            var footerPart = mainPart.Parts(WordPackageView.FooterRelationshipType).First();

            Assert.Single(LocatedImageParts(footerPart));
            Assert.Empty(LocatedImageParts(mainPart));
            Assert.Empty(defaultHeader.Images);
            Assert.Empty(LocatedImageParts(mainPart.Parts(WordPackageView.HeaderRelationshipType).First()));

            document.Save();
        }

        private static IEnumerable<WordPartView> LocatedImageParts(WordPartView part) => part.Parts(WordPackageView.ImageRelationshipType);
    }
}
