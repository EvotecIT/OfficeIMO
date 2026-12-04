using OfficeIMO.OpenXml.Internal;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Word;
using Xunit;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CloningTheFinalSectionKeepsItsFirstPageSettings() {
            using var stream = new MemoryStream();
            using (WordDocument document = WordDocument.Create(stream)) {
                document.AddParagraph("Body");
                document.PageSetup.DifferentFirstPage = true;
                document.Sections[0].PageSetup.FirstPageHeader.AddParagraph("First header");

                WordSection clone = document.Sections[0].CloneSection();

                Assert.True(clone.PageSetup.DifferentFirstPage);
                Assert.True(document.Sections[0].PageSetup.DifferentFirstPage);
                document.Save();
            }

            stream.Position = 0;
            using (WordDocument document = WordDocument.Load(stream)) {
                Assert.Equal(2, document.Sections.Count);
                foreach (WordSection section in document.Sections) {
                    Assert.True(section.PageSetup.DifferentFirstPage);
                    Assert.Equal("First header", section.PageSetup.FirstPageHeader.Paragraphs.Single().Text);
                    Assert.Equal("Body", section.Paragraphs.Single(paragraph => paragraph.Text.Length > 0).Text);
                }
            }
        }

        [Fact]
        public void CloningTheFinalSectionKeepsTheTerminalBodyExtensionLast() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Body");
            OfficeXmlNode body = WordPackageXml.Main(document).Root.WChild("body");
            OfficeXmlNode extension = body.Append(body.CreateElement(W, "extLst"));

            document.Sections[0].CloneSection();

            var children = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in body.Children()) children.Add(child);
            Assert.Equal(new[] { "p", "p", "p", "sectPr", "extLst" }, children.Select(child => child.LocalName).ToArray());
            Assert.Equal(extension, body.LastChild);
            Assert.True(children[1].WChild("pPr").WChild("sectPr").Exists);
            Assert.Equal(new[] { "Body", "Body" }, document.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length > 0).ToArray());
        }
    }
}
