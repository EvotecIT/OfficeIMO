using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private const string LinkMarkupNamespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

        // Each case gives what Word's own compare writes for the pair: the text inside w:ins and w:del, and which links stay.
        [Theory]
        // Words changed beside a link: the link isn't touched.
        [InlineData("See {a|the portal} today.", "See {a|the portal} now.", "today", "now", 1)]
        // Words changed in it: the field stays and only the words are marked.
        [InlineData("See {a|the old portal} today.", "See {a|the new portal} today.", "old", "new", 0)]
        // Another address, bookmark or tooltip replaces the whole link.
        [InlineData("See {a|the portal} today.", "See {b|the portal} today.", "[HYPERLINK \"https://example.com/a\"]the portal", "[HYPERLINK \"https://example.com/b\"]the portal", 0)]
        [InlineData("See {#one|the part} today.", "See {#two|the part} today.", "[HYPERLINK \\l \"one\"]the part", "[HYPERLINK \\l \"two\"]the part", 0)]
        [InlineData("See {a|the portal} today.", "See {a~Say \"hi\"|the portal} today.", "[HYPERLINK \"https://example.com/a\"]the portal", "[HYPERLINK \"https://example.com/a\" \\o \"Say \\\"hi\\\"\"]the portal", 0)]
        // A link added to or removed from words that stay.
        [InlineData("See the portal today.", "See {a|the portal} today.", "the portal", "[HYPERLINK \"https://example.com/a\"]the portal", 0)]
        [InlineData("See {a|the portal} today.", "See the portal today.", "[HYPERLINK \"https://example.com/a\"]the portal", "the portal", 0)]
        // One of two links with the same text removed.
        [InlineData("{a|Guide} and {b|Guide} here.", "{b|Guide} here.", "[HYPERLINK \"https://example.com/a\"]Guide and ", "", 1)]
        public void CompareTracksChangedLinksAsFieldsLikeWord(string source, string target, string deleted, string inserted, int links) {
            foreach (string place in new[] { "body", "cell", "header", "footnote" }) {
                string output = CompareLinkMarkup(source, target, place, "links", out string sourcePath, out string targetPath);

                using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                    Paragraph paragraph = LinkParagraph(redline, place, out _);
                    Assert.Equal(deleted, string.Concat(paragraph.Elements<DeletedRun>().Select(LinkRevisionText)));
                    Assert.Equal(inserted, string.Concat(paragraph.Elements<InsertedRun>().Select(LinkRevisionText)));
                    Assert.Equal(links, paragraph.Descendants<Hyperlink>().Count());
                    Assert.Empty(paragraph.Descendants<Hyperlink>().SelectMany(link => link.Descendants().Where(node => node is InsertedRun or DeletedRun)));
                }

                AssertLinkParagraphsMatch(ResolveRedline(output, output, accept: true), targetPath, place);
                AssertLinkParagraphsMatch(ResolveRedline(output, output, accept: false), sourcePath, place);
            }
        }

        [Fact]
        public void CompareMarksOnlyTheChangedWordsInAFieldResult() {
            const string field = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> REF part \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
            const string end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
            string output = CompareLinkMarkup($"See {field}Old part{end} here.", $"See {field}New part{end} here.", "body", "field", out string sourcePath, out string targetPath);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                Paragraph paragraph = LinkParagraph(redline, "body", out _);
                Assert.Equal("Old", string.Concat(paragraph.Elements<DeletedRun>().Select(LinkRevisionText)));
                Assert.Equal("New", string.Concat(paragraph.Elements<InsertedRun>().Select(LinkRevisionText)));
                Assert.Equal(3, paragraph.Elements<Run>().SelectMany(run => run.Elements<FieldChar>()).Count());
            }
            AssertLinkParagraphsMatch(ResolveRedline(output, output, accept: true), targetPath, "body");
            AssertLinkParagraphsMatch(ResolveRedline(output, output, accept: false), sourcePath, "body");
        }

        /// <summary>
        /// Compares two documents whose paragraph is written as text with links in braces, <c>{address~tooltip|text}</c> or
        /// <c>{#bookmark|text}</c>, and returns the redline's path.
        /// </summary>
        private string CompareLinkMarkup(string source, string target, string place, string name, out string sourcePath, out string targetPath) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_redline_{name}_{place}_");
            sourcePath = prefix + "source.docx";
            targetPath = prefix + "target.docx";
            WriteLinkDocument(sourcePath, source, place);
            WriteLinkDocument(targetPath, target, place);
            string output = prefix + "output.docx";
            WordDocumentComparer.Compare(sourcePath, targetPath, output);
            return output;
        }

        private static void WriteLinkDocument(string path, string markup, string place) {
            using WordprocessingDocument package = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
            MainDocumentPart main = package.AddMainDocumentPart();
            main.Document = new Document(new Body(new Paragraph(new Run(new Text("Introduction"))), new SectionProperties()));
            Body body = main.Document.Body!;
            var closing = new Paragraph(new Run(new Text("Closing")));
            body.InsertBefore(closing, body.LastChild);
            switch (place) {
                case "body":
                    body.InsertBefore(CreateLinkParagraph(main, markup), closing);
                    break;
                case "cell":
                    body.InsertBefore(new Table(new TableProperties(), new TableGrid(new GridColumn()), new TableRow(new TableCell(CreateLinkParagraph(main, markup)))), closing);
                    break;
                case "header":
                    HeaderPart header = main.AddNewPart<HeaderPart>();
                    header.Header = new Header(CreateLinkParagraph(header, markup));
                    body.Elements<SectionProperties>().Single().Append(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(header) });
                    break;
                default:
                    FootnotesPart notes = main.AddNewPart<FootnotesPart>();
                    notes.Footnotes = new Footnotes(new Footnote(CreateLinkParagraph(notes, markup)) { Id = 1 });
                    closing.Append(new Run(new FootnoteReference { Id = 1 }));
                    break;
            }
        }

        private static Paragraph CreateLinkParagraph(OpenXmlPart part, string markup) {
            var content = new System.Text.StringBuilder($"<w:p {LinkMarkupNamespaces}>");
            for (int position = 0; position < markup.Length;) {
                int next = markup.IndexOfAny(new[] { '{', '<' }, position);
                AppendText(markup.Substring(position, (next < 0 ? markup.Length : next) - position));
                if (next < 0) break;
                if (markup[next] == '<') {
                    position = markup.IndexOf("</w:r>", next, StringComparison.Ordinal) + 6;
                    content.Append(markup, next, position - next);
                    continue;
                }
                position = markup.IndexOf('}', next) + 1;
                string[] link = markup.Substring(next + 1, position - next - 2).Split('|');
                string[] address = link[0].Split('~');
                content.Append("<w:hyperlink w:history=\"1\"");
                if (address[0][0] == '#') content.Append(" w:anchor=\"").Append(address[0].Substring(1)).Append('"');
                else content.Append(" r:id=\"").Append(part.AddHyperlinkRelationship(new Uri("https://example.com/" + address[0]), true).Id).Append('"');
                if (address.Length > 1) content.Append(" w:tooltip=\"").Append(address[1].Replace("\"", "&quot;")).Append('"');
                content.Append('>');
                AppendText(link[1]);
                content.Append("</w:hyperlink>");
            }
            return new Paragraph(content.Append("</w:p>").ToString());

            void AppendText(string text) {
                if (text.Length > 0) content.Append("<w:r><w:t xml:space=\"preserve\">").Append(text).Append("</w:t></w:r>");
            }
        }

        private static Paragraph LinkParagraph(WordprocessingDocument package, string place, out OpenXmlPart part) {
            MainDocumentPart main = package.MainDocumentPart!;
            part = place switch {
                "header" => main.HeaderParts.Single(),
                "footnote" => main.FootnotesPart!,
                _ => main
            };
            return place switch {
                "body" => main.Document.Body!.Elements<Paragraph>().ElementAt(1),
                "cell" => main.Document.Body!.Descendants<TableCell>().Single().Elements<Paragraph>().Single(),
                "footnote" => main.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(note => note.Id!.Value == 1).Elements<Paragraph>().Single(),
                _ => part.RootElement!.Elements<Paragraph>().Single()
            };
        }

        private static string LinkRevisionText(OpenXmlElement revision) => string.Concat(revision.Descendants().Select(node => node switch {
            FieldCode or DeletedFieldCode => "[" + node.InnerText + "]",
            Text or DeletedText => node.InnerText,
            _ => string.Empty
        }));

        /// <summary>Checks that the resolved paragraph has the text, links and field instructions of the document it came from.</summary>
        private static void AssertLinkParagraphsMatch(string resolvedPath, string expectedPath, string place) {
            using WordprocessingDocument resolved = WordprocessingDocument.Open(resolvedPath, false);
            using WordprocessingDocument expected = WordprocessingDocument.Open(expectedPath, false);
            Assert.Equal(Describe(expected), Describe(resolved));

            string Describe(WordprocessingDocument package) {
                Paragraph paragraph = LinkParagraph(package, place, out OpenXmlPart part);
                Assert.Empty(paragraph.Descendants().Where(node => node is InsertedRun or DeletedRun));
                return string.Concat(paragraph.Elements().Select(node => node is not Hyperlink link ? LinkRevisionText(node)
                    : $"{{{(link.Id?.Value is { } id ? part.HyperlinkRelationships.Single(relationship => relationship.Id == id).Uri.OriginalString : null)}#{link.Anchor?.Value}~{link.Tooltip?.Value}~{link.History?.Value}|{link.InnerText}}}"));
            }
        }
    }
}
