using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private static string SectionRedline(string source, string target) {
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions());
            return output;
        }

        // The pages of a removed section belong to the section after it, so they show the header added there.
        [Fact]
        public void CompareRedlineShowsAnAddedHeaderFromTheRemovedSectionOn() {
            string source = WriteRedlineBody("section_header_source", "<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>");
            string target = WriteRedlineBody("section_header_target", "<w:p><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>");
            using (WordprocessingDocument package = WordprocessingDocument.Open(target, true)) {
                MainDocumentPart main = package.MainDocumentPart!;
                HeaderPart header = main.AddNewPart<HeaderPart>();
                header.Header = new Header(new Paragraph(new Run(new Text("Added header"))));
                main.Document!.Body!.Elements<SectionProperties>().Last().PrependChild(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(header) });
            }
            string output = SectionRedline(source, target);
            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                MainDocumentPart main = redline.MainDocumentPart!;
                string[] shown = main.Document!.Body!.Descendants<SectionProperties>()
                    .Select(section => Assert.Single(section.Elements<HeaderReference>()).Id!.Value!).ToArray();
                Assert.Equal(2, shown.Length);
                Assert.All(shown, id => Assert.Equal("Added header", ((HeaderPart)main.GetPartById(id)).Header!.Descendants<InsertedRun>().Single().InnerText));
            }
            // The header stays with the section that is left.
            using WordprocessingDocument accepted = WordprocessingDocument.Open(ResolveRedline(output, output, accept: true), false);
            SectionProperties left = Assert.Single(accepted.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>());
            Assert.Equal("Added header", ((HeaderPart)accepted.MainDocumentPart.GetPartById(Assert.Single(left.Elements<HeaderReference>()).Id!.Value!)).Header!.InnerText);
        }

        // Page numbers from Word's gallery are a content control that is the whole footer.
        [Fact]
        public void CompareRedlineAddsNoLineAfterARemovedFooterInsideAContentControl() {
            const string body = "<w:p><w:r><w:t>Text</w:t></w:r></w:p>";
            string source = WriteRedlineBody("section_footer_source", body);
            using (WordprocessingDocument package = WordprocessingDocument.Open(source, true)) {
                MainDocumentPart main = package.MainDocumentPart!;
                FooterPart footer = main.AddNewPart<FooterPart>();
                footer.Footer = new Footer(new SdtBlock(new SdtProperties(new Tag { Val = "pages" }), new SdtContentBlock(new Paragraph(new Run(new Text("Page one"))))));
                main.Document!.Body!.Elements<SectionProperties>().Last().PrependChild(new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footer) });
            }
            string output = SectionRedline(source, WriteRedlineBody("section_footer_target", body));
            foreach (bool? accept in new bool?[] { null, true, false }) {
                using WordprocessingDocument document = WordprocessingDocument.Open(accept is bool choice ? ResolveRedline(output, output, choice) : output, false);
                Footer footer = Assert.Single(document.MainDocumentPart!.FooterParts).Footer!;
                Assert.Single(footer.Descendants<Paragraph>());
                Assert.Equal(accept == true ? string.Empty : "Page one", footer.InnerText);
            }
        }

        // The mark that ends the document isn't left on a removed section break before other removed text.
        [Theory]
        [InlineData("<w:p><w:r><w:t>Seven five eleven</w:t></w:r></w:p><w:p/>")]
        [InlineData("<w:p/>")]
        public void AcceptingARedlineTakesARemovedSectionBeforeTheLastTextAway(string edited) {
            string Text(params string[] lines) => string.Concat(lines.Select(line => $"<w:p><w:r><w:t>{line}</w:t></w:r></w:p>"));
            string source = WriteRedlineBody("section_end_source", Text("Alpha tango golf") +
                "<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Golf papa oscar</w:t></w:r></w:p>" + Text("Echo foxtrot delta"));
            string target = WriteRedlineBody("section_end_target", edited);
            string output = SectionRedline(source, target);
            using (WordprocessingDocument accepted = WordprocessingDocument.Open(ResolveRedline(output, output, accept: true), false)) {
                Assert.Single(accepted.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>());
            }
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Equal(2, rejected.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Count());
        }

        // A removed text box comes back in its own paragraph, with that paragraph's formatting, section break and header.
        [Fact]
        public void RejectingARedlineRestoresTheParagraphOfARemovedTextBox() {
            const string box = "<w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"900000\" cy=\"300000\"/><wp:docPr id=\"7\" name=\"Box\"/>" +
                "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
                "<wps:cNvSpPr/><wps:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:pPr><w:ind w:left=\"101\"/></w:pPr><w:r><w:t>Boxed words</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
            const string before = "<w:p><w:r><w:t>Before</w:t></w:r></w:p>", after = "<w:p><w:r><w:t>After</w:t></w:r></w:p>";
            string source = WriteRedlineBody("section_box_source", before + "<w:p><w:pPr><w:jc w:val=\"right\"/><w:sectPr/></w:pPr>" + box + "</w:p>" + after);
            string target = WriteRedlineBody("section_box_target", before + after);
            foreach (string path in new[] { source, target }) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                MainDocumentPart main = package.MainDocumentPart!;
                HeaderPart header = main.AddNewPart<HeaderPart>();
                header.Header = new Header(new Paragraph(new Run(new Text("Shared header"))));
                foreach (SectionProperties section in main.Document!.Body!.Descendants<SectionProperties>()) {
                    section.PrependChild(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(header) });
                }
            }
            string output = SectionRedline(source, target);
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Paragraph holder = Assert.Single(rejected.MainDocumentPart!.Document!.Body!.Elements<Paragraph>(), paragraph => paragraph.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            Assert.Null(holder.ParagraphProperties!.Indentation);
            Assert.Equal(JustificationValues.Right, holder.ParagraphProperties.Justification!.Val!.Value);
            string shown = Assert.Single(holder.ParagraphProperties.SectionProperties!.Elements<HeaderReference>()).Id!.Value!;
            Assert.Equal("Shared header", ((HeaderPart)rejected.MainDocumentPart.GetPartById(shown)).Header!.InnerText);
        }

        // Cells holding custom markup aren't rebuilt block by block, but their rows are removed all the same.
        [Theory]
        [InlineData("")]
        [InlineData("<w:r><w:t>Kilo lima</w:t></w:r>")]
        public void AcceptingARedlineTakesARemovedTableWithCustomMarkupAway(string content) {
            const string before = "<w:p><w:r><w:t>Before</w:t></w:r></w:p>", after = "<w:p><w:r><w:t>After</w:t></w:r></w:p>";
            string source = WriteRedlineBody("custom_table_source", before + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:customXml w:element=\"note\"><w:p>" +
                content + "</w:p></w:customXml></w:tc></w:tr></w:tbl>" + after);
            string output = SectionRedline(source, WriteRedlineBody("custom_table_target", before + after));
            Assert.Equal("Before|After", ReadBlocks(ResolveRedline(output, output, accept: true)));
            Assert.Equal(content.Length == 0 ? "Before|[]|After" : "Before|[Kilo lima]|After", ReadBlocks(ResolveRedline(output, output, accept: false)));
        }

        // Each block is a paragraph, "_" a blank one, "[text]" a table with one cell and "§" ends a section.
        private string BlocksDocument(string name, string blocks) => WriteRedlineBody(name, string.Concat(blocks.Split('|').Select(block =>
            block.StartsWith("[", StringComparison.Ordinal)
                ? "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>" + BlockParagraph(block.Trim('[', ']')) + "</w:tc></w:tr></w:tbl>"
                : BlockParagraph(block))));

        private static string BlockParagraph(string text) =>
            "<w:p>" + (text.EndsWith("§", StringComparison.Ordinal) ? "<w:pPr><w:sectPr/></w:pPr>" : "") +
            (text.TrimEnd('§') is { Length: > 0 } words && words != "_" ? "<w:r><w:t>" + words + "</w:t></w:r>" : "") + "</w:p>";

        private static string ReadBlocks(string path) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, false);
            return string.Join("|", document.MainDocumentPart!.Document!.Body!.ChildElements.Where(block => block is Paragraph or Table).Select(block =>
                block is Table ? "[" + block.InnerText + "]"
                : (block.InnerText.Length == 0 ? "_" : block.InnerText) + (block.Descendants<SectionProperties>().Any() ? "§" : "")));
        }

        [Theory]
        // Tables without text.
        [InlineData("Alpha tango|[]|Golf papa", "Alpha tango|Golf papa")]
        // New text in front of a removed table or a removed section break.
        [InlineData("[Alpha tango]|_", "Seven five eleven|Two nine four")]
        [InlineData("Alpha tango|Golf papa§|Echo delta", "Seven five|Two nine|_")]
        // A blank paragraph that ends the edited document.
        [InlineData("Alpha tango|Golf papa|Echo delta", "_|Seven five|_")]
        // Text that stood on the other side of a table both documents have.
        [InlineData("[Alpha tango]|[Kilo lima]|Golf papa", "Seven five|Two nine|[Alpha tango]|Six ten one")]
        [InlineData("Golf papa|Shared words|Echo delta|[Alpha tango]|_", "[Alpha tango]|Shared words|Seven five|_")]
        public void RejectingARedlineRestoresTheOriginalBlocks(string original, string edited) {
            string output = SectionRedline(BlocksDocument("blocks_source", original), BlocksDocument("blocks_target", edited));
            Assert.Equal(original, ReadBlocks(ResolveRedline(output, output, accept: false)));
        }

        // Only the version of the text that is read can have tracked changes, so the redline holds no other one.
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineKeepsTheReadVersionOfAlternateText(bool inOriginal) {
            const string plain = "<w:p><w:r><w:t>Golf papa oscar</w:t></w:r></w:p><w:p/>";
            const string alternate = "<w:p><w:r><w:t>Alpha </w:t></w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\">" +
                "<mc:Choice Requires=\"w14\"><w:r><w:t>newer</w:t></w:r></mc:Choice><mc:Fallback><w:r><w:t>older</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p><w:p/>";
            string source = WriteRedlineBody("alternate_source", inOriginal ? alternate : plain), target = WriteRedlineBody("alternate_target", inOriginal ? plain : alternate);
            byte[] original = File.ReadAllBytes(source);
            string output = SectionRedline(source, target);
            Assert.Equal(original, File.ReadAllBytes(source));
            Assert.Equal(inOriginal ? "Golf papa oscar|_" : "Alpha newer|_", ReadBlocks(ResolveRedline(output, output, accept: true)));
            Assert.Equal(inOriginal ? "Alpha newer|_" : "Golf papa oscar|_", ReadBlocks(ResolveRedline(output, output, accept: false)));
        }

        // A drawing inside the version that is read keeps both of its forms, and the prefixes they require.
        [Fact]
        public void CompareRedlineKeepsBothFormsOfADrawingInAlternateText() {
            const string drawing = "<w:r><mc:AlternateContent><mc:Choice Requires=\"x1\"><w:t>new form</w:t></mc:Choice><mc:Fallback><w:t>old form</w:t></mc:Fallback></mc:AlternateContent></w:r>";
            const string alternate = "<w:p><w:r><w:t>Alpha</w:t></w:r></w:p><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\">" +
                "<mc:Choice Requires=\"w14\" xmlns:x1=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><w:p>" + drawing + "</w:p></mc:Choice><mc:Fallback><w:p/></mc:Fallback></mc:AlternateContent>";
            string output = SectionRedline(WriteRedlineBody("alternate_drawing_source", alternate + "<w:p><w:r><w:t>Golf</w:t></w:r></w:p>"),
                WriteRedlineBody("alternate_drawing_target", alternate + "<w:p><w:r><w:t>Papa</w:t></w:r></w:p>"));
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            var kept = Assert.Single(redline.MainDocumentPart!.Document!.Body!.Descendants<DocumentFormat.OpenXml.AlternateContent>());
            Assert.IsType<Run>(kept.Parent);
            Assert.NotNull(kept.GetFirstChild<DocumentFormat.OpenXml.AlternateContentFallback>());
            Assert.Equal("http://schemas.microsoft.com/office/word/2010/wordprocessingShape", kept.GetFirstChild<DocumentFormat.OpenXml.AlternateContentChoice>()!.LookupNamespace("x1"));
        }

        // Data other programs keep in an extension list isn't part of the text, so both of its versions stay.
        [Fact]
        public void CompareRedlineLeavesAlternateTextInExtensionListsAlone() {
            const string drawing = "<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"900000\" cy=\"300000\"/><wp:docPr id=\"7\" name=\"Box\">" +
                "<a:extLst xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:ext uri=\"{11111111-2222-3333-4444-555555555555}\"><w:p><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\">" +
                "<mc:Choice Requires=\"w14\"><w:r><w:t>new data</w:t></w:r></mc:Choice><mc:Fallback><w:r><w:t>old data</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p></a:ext></a:extLst></wp:docPr></wp:inline></w:drawing></w:r></w:p>";
            string output = SectionRedline(WriteRedlineBody("extension_source", drawing + "<w:p><w:r><w:t>Golf</w:t></w:r></w:p>"),
                WriteRedlineBody("extension_target", drawing + "<w:p><w:r><w:t>Papa</w:t></w:r></w:p>"));
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            using var reader = new StreamReader(redline.MainDocumentPart!.GetStream());
            string markup = reader.ReadToEnd();
            Assert.Contains("new data", markup);
            Assert.Contains("old data", markup);
        }
    }
}
