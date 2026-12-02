using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ParagraphXmlPreservesWhitespaceOnlyTextWithoutKeepingIndentation(bool openSdk) {
            XNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            using WordDocument document = WordDocument.Create();
            if (openSdk) _ = document._wordprocessingDocument;
            WordParagraph paragraph = document.AddParagraphFromXml($"""
                <w:p xmlns:w="{word}">
                  <w:r><w:t> </w:t></w:r>
                </w:p>
                """);

            string xml = paragraph.ToXml();
            Assert.DoesNotContain("\n", xml);
            Assert.Equal(" ", XElement.Parse(xml, LoadOptions.PreserveWhitespace).Descendants(word + "t").Single().Value);
            using var saved = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
            using Stream part = saved.GetEntry("word/document.xml")!.Open();
            Assert.Equal(" ", XElement.Load(part, LoadOptions.PreserveWhitespace).Descendants(word + "t").Single().Value);
        }

#if NET
        [Fact]
        public void ParagraphXmlPreservesCarriageReturnCharacterReferences() {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            using WordDocument document = WordDocument.Create();
            Assert.True(document.IsSdkDeferred);
            WordParagraph paragraph = document.AddParagraphFromXml($"""
                <w:p xmlns:w="{w}"><w:r><w:t xml:space="preserve">A&#xD;B</w:t></w:r></w:p>
                """);
            Assert.Equal("A\rB", XElement.Parse(paragraph.ToXml()).Descendants(w + "t").Single().Value);

            using var saved = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
            using Stream part = saved.GetEntry("word/document.xml")!.Open();
            Assert.Equal("A\rB", XElement.Load(part).Descendants(w + "t").Single().Value);
        }
#endif

        [Fact]
        public void ParagraphXmlKeepsCommentsAndCompatibilityBindingsWhenWritten() {
            const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            const string mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraphFromXml($"""
                <w:p xmlns:w="{w}" xmlns:mc="{mc}" xmlns:x="urn:officeimo:paragraph">
                  <!--before--><?authoring test?><mc:AlternateContent><mc:Choice Requires="x">
                  <w:r><w:t>Choice</w:t></w:r></mc:Choice><mc:Fallback>
                  <w:r><w:t>Fallback</w:t></w:r></mc:Fallback></mc:AlternateContent><!--after-->
                </w:p>
                """);
            Assert.IsType<WordSection>(paragraph.Parent);
            AssertOwnedXml(paragraph.ToXml());

            using var saved = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
            using Stream part = saved.GetEntry("word/document.xml")!.Open();
            XElement written = XElement.Load(part).Descendants(XName.Get("p", w)).Single();
            AssertOwnedXml(written.ToString(SaveOptions.DisableFormatting));
#if NET
            Assert.True(document.IsSdkDeferred);
#endif

            static void AssertOwnedXml(string xml) {
                Assert.Contains("<!--before-->", xml);
                Assert.Contains("<?authoring test?>", xml);
                Assert.Contains("xmlns:x=\"urn:officeimo:paragraph\"", xml);
                Assert.Contains("Requires=\"x\"", xml);
                Assert.Contains("<!--after-->", xml);
            }
        }

#if NET
        [Fact]
        public void ParagraphXmlKeepsTerminalBodyExtensionsLast() {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XNamespace extension = "urn:officeimo:word-body";
            using var source = new MemoryStream();
            using (WordDocument seed = WordDocument.Create()) seed.Save(source);
            using (var archive = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
                XElement root;
                using (Stream input = entry.Open()) root = XElement.Load(input);
                root.Element(w + "body")!.Add(new XElement(extension + "extLst",
                    new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "Opaque paragraph")))));
                entry.Delete();
                using Stream output = archive.CreateEntry("word/document.xml").Open();
                root.Save(output);
            }

            source.Position = 0;
            using WordDocument document = WordDocument.Load(source);
            Assert.True(document.IsSdkDeferred);
            document.AddParagraphFromXml($"""<w:p xmlns:w="{w}"><w:r><w:t>Added paragraph</w:t></w:r></w:p>""");
            using var saved = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
            using Stream documentPart = saved.GetEntry("word/document.xml")!.Open();
            XElement body = XElement.Load(documentPart).Element(w + "body")!;
            Assert.Equal("Added paragraph", Assert.Single(body.Elements(w + "p")).Value);
            XElement last = body.Elements().Last();
            Assert.Equal(extension + "extLst", last.Name);
            Assert.Equal("Opaque paragraph", last.Value);
        }
#endif

        [Fact]
        public void ParagraphXmlRejectsAnEmbeddedXmlDeclarationBeforeChangingTheBody() {
            using WordDocument document = WordDocument.Create();
            const string xml = """<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><?xml version="1.0"?></w:p>""";
            Assert.Throws<System.Xml.XmlException>(() => document.AddParagraphFromXml(xml));
            Assert.Empty(document.Paragraphs);
        }

        [Fact]
        public void ParagraphXmlLeavesCompatibilityPrefixesDeclaredOnAnAttachedSdkParagraph() {
            const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            const string mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            using WordDocument document = WordDocument.Create();
            document._wordprocessingDocument.MainDocumentPart!.Document!.AddNamespaceDeclaration("x", "urn:officeimo:paragraph");
            WordParagraph paragraph = document.AddParagraphFromXml($"""
                <w:p xmlns:w="{w}" xmlns:mc="{mc}" xmlns:x="urn:officeimo:paragraph">
                  <mc:AlternateContent><mc:Choice Requires="x"><w:r/></mc:Choice><mc:Fallback><w:r/></mc:Fallback></mc:AlternateContent>
                </w:p>
                """);
            XElement xml = XElement.Parse(paragraph.ToXml());
            Assert.Equal("urn:officeimo:paragraph", xml.GetNamespaceOfPrefix("x")?.NamespaceName);
        }

        [Fact]
        public void Test_ParagraphXmlRoundTrip() {
            string filePath = Path.Combine(_directoryWithFiles, "ParagraphXmlRoundTrip.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Example text");
                string xml = paragraph.ToXml();

                var cloned = document.AddParagraphFromXml(xml);

                Assert.Equal(paragraph.ToXml(), cloned.ToXml());
                Assert.Equal(2, document.Paragraphs.Count);
                document.Save();
            }
        }
    }
}
