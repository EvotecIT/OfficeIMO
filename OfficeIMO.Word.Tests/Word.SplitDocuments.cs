using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_SplitByHeadingRetainsPreambleAndSectionMarkup(bool equation) {
            string preamble = equation
                ? "<w:p><m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath></w:p>"
                : """
                    <w:p><mc:AlternateContent>
                       <mc:Choice Requires="future"><w:r><w:t>Stored variant</w:t></w:r></mc:Choice>
                       <mc:Fallback/>
                    </mc:AlternateContent></w:p>
                    """;
            string documentXml = $$"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                            xmlns:future="urn:officeimo:test:future">
                  <w:body>
                    {{preamble}}
                    <w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>
                    <w:sectPr><!--retain section comment--><?preserve section?></w:sectPr>
                  </w:body>
                </w:document>
                """;
            using var input = new MemoryStream();
            using (WordprocessingDocument package = WordprocessingDocument.Create(input, WordprocessingDocumentType.Document, true)) {
                using var markup = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(documentXml), writable: false);
                package.AddMainDocumentPart().FeedData(markup);
            }
            input.Position = 0;
            using WordDocument source = WordDocument.Load(input);
            source.DocumentVariables["Draft"] = "Pending";
            IReadOnlyList<WordDocument> pieces = source.SplitByHeading();
            try {
#if NET
                Assert.True(source.IsSdkDeferred);
#endif
                Assert.Equal(2, pieces.Count);
                Assert.Equal("Pending", pieces[0].DocumentVariables["Draft"]);
                using var bytes = new MemoryStream(pieces[0].ToBytes(), writable: false);
                using var zip = new System.IO.Compression.ZipArchive(bytes, System.IO.Compression.ZipArchiveMode.Read);
                using Stream part = zip.GetEntry("word/document.xml")!.Open();
                var body = System.Xml.Linq.XDocument.Load(part).Root!.Elements().Single();
                var text = System.Xml.Linq.XName.Get("t", equation
                    ? "http://schemas.openxmlformats.org/officeDocument/2006/math"
                    : "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
                Assert.Equal(equation ? "x+1" : "Stored variant", Assert.Single(body.Descendants(text)).Value);
                var section = body.Elements().Single(element => element.Name.LocalName == "sectPr");
                Assert.Contains(section.Nodes().OfType<System.Xml.Linq.XComment>(), node => node.Value == "retain section comment");
                Assert.Contains(section.Nodes().OfType<System.Xml.Linq.XProcessingInstruction>(), node => node.Target == "preserve");
            } finally {
                foreach (WordDocument piece in pieces) piece.Dispose();
            }
        }

        [Fact]
        public void Test_SplitBySectionKeepsInheritedHeadersAndOnlyUsedParts() {
            string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            using var source = WordDocument.Create();
            _ = source.PageSetup.Header;
            source.PageSetup.GetHeader(WordHeaderFooterType.Default)!.AddParagraph("Report header");
            source.AddParagraph("Cover").AddImage(imagePath, OfficeLength.Pixels(32), OfficeLength.Pixels(32));
            source.AddParagraph("Cover note").AddFootNote("Cover footnote");

            WordSection landscape = source.AddSection();
            landscape.PageSetup.Orientation = OfficePageOrientation.Landscape;
            source.AddParagraph("Findings").AddComment("Reviewer", "R", "Check findings");
            WordList list = source.AddList(WordListStyle.Numbered);
            list.AddItem("First finding");

            source.AddSection();
            source.AddParagraph("Appendix").AddEndNote("Appendix endnote");

            IReadOnlyList<WordDocument> pieces = source.SplitBySection();
            try {
                Assert.Equal(3, pieces.Count);

                WordPartView cover = Reload(pieces[0], out WordDocument coverDocument);
                WordPartView findings = Reload(pieces[1], out WordDocument findingsDocument);
                WordPartView appendix = Reload(pieces[2], out WordDocument appendixDocument);
                using (coverDocument)
                using (findingsDocument)
                using (appendixDocument) {
                    Assert.Equal(new[] { "Cover", "Cover note" }, Texts(coverDocument));
                    Assert.Equal(new[] { "Findings", "First finding" }, Texts(findingsDocument));
                    Assert.Equal(new[] { "Appendix" }, Texts(appendixDocument));

                    // Sections that inherit the report header in the source still show it.
                    foreach (WordDocument piece in new[] { coverDocument, findingsDocument, appendixDocument }) {
                        Assert.Single(piece.Sections);
                        Assert.Contains("Report header", piece.Sections[0].PageSetup.GetHeader(WordHeaderFooterType.Default)!.Paragraphs.Select(p => p.Text));
                    }
                    Assert.Equal(OfficePageOrientation.Landscape, findingsDocument.Sections[0].PageSetup.Size.Orientation);

                    // Each piece carries only the parts, notes, comments and lists its own content uses.
                    Assert.Single(cover.Parts(WordPackageView.ImageRelationshipType));
                    Assert.Empty(findings.Parts(WordPackageView.ImageRelationshipType));
                    Assert.Empty(appendix.Parts(WordPackageView.ImageRelationshipType));
                    Assert.Single(cover.Parts(WordPackageView.HeaderRelationshipType));
                    Assert.Single(UserNotes(WordPartXml.Footnotes(coverDocument)));
                    Assert.Empty(UserNotes(WordPartXml.Footnotes(appendixDocument)));
                    Assert.Single(UserNotes(WordPartXml.Endnotes(appendixDocument)));
                    Assert.Empty(UserNotes(WordPartXml.Endnotes(coverDocument)));
                    Assert.Equal("Check findings", Assert.Single(WordPartXml.Comments(findingsDocument)!.Elements<Comment>()).InnerText);
                    Assert.Empty(WordPartXml.Comments(coverDocument)?.Elements<Comment>() ?? Enumerable.Empty<Comment>());
                    Assert.Single(WordPartXml.Numbering(findingsDocument)!.Elements<NumberingInstance>());
                    Assert.Empty(WordPartXml.Numbering(coverDocument)?.Elements<NumberingInstance>() ?? Enumerable.Empty<NumberingInstance>());

                    AssertMergedDocumentIsValid(coverDocument);
                    AssertMergedDocumentIsValid(findingsDocument);
                    AssertMergedDocumentIsValid(appendixDocument);
                }
            } finally {
                foreach (WordDocument piece in pieces) piece.Dispose();
            }
        }

        [Fact]
        public void Test_SplitByHeadingStartsAtLevelAndTrimsMarkersCrossingPieces() {
            using var source = WordDocument.Create();
            source.AddParagraph("Report title");
            source.AddParagraph("Chapter A").Style = WordParagraphStyles.Heading1;
            WordParagraph opening = source.AddParagraph("Opening text");
            source.AddParagraph("Detail A.1").Style = WordParagraphStyles.Heading2;
            source.AddParagraph("Chapter B").Style = WordParagraphStyles.Heading1;
            WordParagraph closing = source.AddParagraph("Closing text");

            // A bookmark and a complex field that start in chapter A and end in chapter B.
            WordPartXml.EditBody(source, body => {
                Paragraph openingParagraph = body.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == opening.Text);
                Paragraph closingParagraph = body.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == closing.Text);
                openingParagraph.InsertAfter(new BookmarkStart { Id = "7", Name = "Span" }, openingParagraph.ParagraphProperties);
                openingParagraph.Append(
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" QUOTE \"spanning\" ")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
                closingParagraph.InsertAfter(new Run(new FieldChar { FieldCharType = FieldCharValues.End }), closingParagraph.ParagraphProperties);
                closingParagraph.Append(new BookmarkEnd { Id = "7" });
            });

            IReadOnlyList<WordDocument> chapters = source.SplitByHeading();
            IReadOnlyList<WordDocument> sections = source.SplitByHeading(2);
            try {
                Assert.Equal(new[] { "Report title" }, Texts(chapters[0]));
                Assert.Equal(new[] { "Chapter A", "Opening text", "Detail A.1" }, Texts(chapters[1]));
                Assert.Equal(new[] { "Chapter B", "Closing text" }, Texts(chapters[2]));
                Assert.Equal(3, chapters.Count);
                Assert.Equal(new[] { "Detail A.1" }, Texts(sections[2]));
                Assert.Equal(4, sections.Count);

                foreach (WordDocument piece in chapters.Concat(sections)) {
                    Body body = Body(piece);
                    Assert.Empty(body.Descendants<BookmarkStart>());
                    Assert.Empty(body.Descendants<BookmarkEnd>());
                    var marks = body.Descendants<FieldChar>().Select(mark => mark.FieldCharType!.Value).ToList();
                    Assert.Equal(marks.Count(mark => mark == FieldCharValues.Begin), marks.Count(mark => mark == FieldCharValues.End));
                    AssertMergedDocumentIsValid(piece);
                }

                Styles chapterStyles = WordPartXml.Styles(chapters[2]);
                Assert.Contains(chapterStyles.Elements<Style>(), style => style.StyleId == "Heading1");
                Assert.DoesNotContain(chapterStyles.Elements<Style>(), style => style.StyleId == "Heading2");
            } finally {
                foreach (WordDocument piece in chapters.Concat(sections)) piece.Dispose();
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_SplitReadsProtectedSourceAndKeepsImportedPreamble(bool encrypted) {
            const string password = "split-fixture";
            byte[] package;
            using (WordDocument document = WordDocument.Create()) {
                string chunkId = WordPartXml.MainPart(document).AddAlternativeFormatPart(WordAlternativeFormatImportPartType.Html,
                    System.Text.Encoding.UTF8.GetBytes("<html><body><p>Imported</p></body></html>"));
                WordPartXml.EditBody(document, body => body.PrependChild(new AltChunk { Id = chunkId }));
                document.AddParagraph("Chapter").Style = WordParagraphStyles.Heading1;
                package = document.ToBytes(encrypted ? new WordSaveOptions { Password = password } : null);
            }

            using var stream = new MemoryStream(package, writable: false);
            using WordDocument source = WordDocument.Load(stream, new WordLoadOptions {
                AccessMode = DocumentAccessMode.ReadOnly,
                Password = encrypted ? password : null
            });
            IReadOnlyList<WordDocument> sections = source.SplitBySection();
            IReadOnlyList<WordDocument> pieces = source.SplitByHeading();
            try {
                Assert.Equal(new[] { "Chapter" }, Texts(Assert.Single(sections)));
                Assert.Single(Body(sections[0]).Elements<AltChunk>());
                Assert.Equal(2, pieces.Count);
                WordPartView preamble = WordPartXml.MainPart(pieces[0]);
                AltChunk kept = Assert.Single(Body(pieces[0]).Elements<AltChunk>());
                Assert.Equal(WordPackageView.AlternativeFormatRelationshipType, preamble.PartRelationshipType(kept.Id!.Value!));
                Assert.Empty(WordPartXml.MainPart(pieces[1]).Parts(WordPackageView.AlternativeFormatRelationshipType));
                // The pieces are plain packages that save and reopen without the source password.
                using var reopened = WordDocument.Load(new MemoryStream(pieces[1].ToBytes(), writable: false));
                Assert.Equal(new[] { "Chapter" }, Texts(reopened));
            } finally {
                foreach (WordDocument piece in sections.Concat(pieces)) piece.Dispose();
            }
        }

        [Fact]
        public void Test_SplitBySectionDropsReferencesIntoOtherPieces() {
            using var input = new MemoryStream();
            using (WordprocessingDocument package = WordprocessingDocument.Create(input, WordprocessingDocumentType.Document, true)) {
                MainDocumentPart main = package.AddMainDocumentPart();
                main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                    new Style(new StyleName { Val = "Normal" }) { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true },
                    new Style(new StyleName { Val = "Override level" }) { Type = StyleValues.Paragraph, StyleId = "OverrideLevel" });
                main.AddNewPart<NumberingDefinitionsPart>().Numbering = new Numbering(
                    new AbstractNum(new Level(new NumberingFormat { Val = NumberFormatValues.Decimal }, new LevelText { Val = "%1." }) { LevelIndex = 0 }) { AbstractNumberId = 1 },
                    new NumberingInstance(
                        new AbstractNumId { Val = 1 },
                        new LevelOverride(new Level(new ParagraphStyleIdInLevel { Val = "OverrideLevel" }) { LevelIndex = 0 }) { LevelIndex = 0 }) { NumberID = 1 });
                main.AddNewPart<WordprocessingCommentsPart>().Comments = new Comments(
                    new Comment(new Paragraph(new Run(new Text("First note")))) { Id = "1", Author = "Alice" },
                    new Comment(new Paragraph(new Run(new Text("Second note")))) { Id = "2", Author = "Bob" });
                main.AddNewPart<FootnotesPart>().Footnotes = new Footnotes(
                    new Footnote(new Paragraph(new Run(new SeparatorMark()))) { Type = FootnoteEndnoteValues.Separator, Id = -1 },
                    new Footnote(new Paragraph(new Run(new ContinuationSeparatorMark()))) { Type = FootnoteEndnoteValues.ContinuationSeparator, Id = 0 },
                    new Footnote(new Paragraph(new BookmarkStart { Id = "2", Name = "InNote" }, new Run(new Text("Source note")), new BookmarkEnd { Id = "2" })) { Id = 1 });
                main.AddNewPart<WordprocessingPeoplePart>().People = new DocumentFormat.OpenXml.Office2013.Word.People(
                    new DocumentFormat.OpenXml.Office2013.Word.Person { Author = "Alice" },
                    new DocumentFormat.OpenXml.Office2013.Word.Person { Author = "Bob" });
                main.Document = new Document(new Body(
                    new Paragraph(new BookmarkStart { Id = "1", Name = "Target" }, new Run(new Text("One")), new BookmarkEnd { Id = "1" },
                        new Run(new CommentReference { Id = "1" })),
                    new Paragraph(new ParagraphProperties(new SectionProperties())),
                    new Paragraph(new ParagraphProperties(new NumberingProperties(new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 })),
                        new Run(new Text("Two "))),
                    new Paragraph(new Hyperlink(
                        new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!--keep link comment-->"),
                        new Run(new Text("Back to one")),
                        new OpenXmlMiscNode(System.Xml.XmlNodeType.ProcessingInstruction, "<?keep link?>")) { Anchor = "Target" },
                        new Run(new CommentReference { Id = "2" })),
                    new Paragraph(new Run(new FootnoteReference { Id = 1 }), new Hyperlink(new Run(new Text("See the note"))) { Anchor = "InNote" }),
                    new SectionProperties()));
            }

            input.Position = 0;
            using WordDocument source = WordDocument.Load(input);
            IReadOnlyList<WordDocument> pieces = source.SplitBySection();
            try {
                Assert.Equal(2, pieces.Count);

                // The first link's target is in the first piece, so the second keeps its text without the link; the second
                // link's target is in a footnote the second piece keeps.
                Assert.Equal("InNote", Assert.Single(Body(pieces[1]).Descendants<Hyperlink>()).Anchor!.Value);
                Assert.Contains("Back to one", Body(pieces[1]).InnerText);
                // The owned package's element reads don't carry comments or processing instructions, so these read the part's text.
                string mainXml = WordPackageXml.Text(WordPackageXml.Main(pieces[1]));
                int bodyStart = mainXml.IndexOf("<w:body", StringComparison.Ordinal);
                string linkBodyXml = mainXml.Substring(bodyStart, mainXml.IndexOf("</w:body>", bodyStart, StringComparison.Ordinal) - bodyStart);
                Assert.Contains("<!--keep link comment-->", linkBodyXml, StringComparison.Ordinal);
                Assert.Contains("<?keep link?>", linkBodyXml, StringComparison.Ordinal);

                // Each piece names only the reviewer whose comment it kept.
                string Authors(WordDocument piece) {
                    string peopleId = WordPartXml.MainPart(piece).Relationships.Single(relationship => relationship.Type == WordPackageView.PeopleRelationshipType).Id;
                    return string.Join(",", WordPartXml.PartById(piece, peopleId, xml => new DocumentFormat.OpenXml.Office2013.Word.People(xml))!
                        .Elements<DocumentFormat.OpenXml.Office2013.Word.Person>().Select(person => person.Author!.Value));
                }
                Assert.Equal("Alice", Authors(pieces[0]));
                Assert.Equal("Bob", Authors(pieces[1]));

                // A style named only by a list's level override stays with the list.
                Assert.Contains(WordPartXml.Styles(pieces[1]).Elements<Style>(), style => style.StyleId == "OverrideLevel");
                Assert.DoesNotContain(WordPartXml.Styles(pieces[0]).Elements<Style>(), style => style.StyleId == "OverrideLevel");

                AssertMergedDocumentIsValid(pieces[0]);
                AssertMergedDocumentIsValid(pieces[1]);
            } finally {
                foreach (WordDocument piece in pieces) piece.Dispose();
            }
        }

        private static WordPartView Reload(WordDocument piece, out WordDocument reloaded) {
            using var stream = new MemoryStream(piece.ToBytes(), writable: false);
            reloaded = WordDocument.Load(stream);
            return WordPartXml.MainPart(reloaded);
        }

        private static Body Body(WordDocument document) => WordPartXml.Body(document);

        private static string[] Texts(WordDocument document) =>
            document.Paragraphs.Select(paragraph => paragraph.Text).Where(text => !string.IsNullOrEmpty(text)).ToArray();

        private static IEnumerable<FootnoteEndnoteType> UserNotes(OpenXmlElement? notes) =>
            notes?.Elements<FootnoteEndnoteType>().Where(note => note.Type == null) ?? Enumerable.Empty<FootnoteEndnoteType>();
    }

    public sealed partial class WordDocumentSettingsRoundTripTests {
        [Fact]
        public void RegeneratingAndSplittingKeepsTheOwnedTableOfContentsAndPendingChanges() {
            using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
            using WordDocument source = WordDocument.Load(fixture);
            source.AddParagraph("First new heading").Style = WordParagraphStyles.Heading1;
            source.AddTableOfContent();
            WordParagraph held = source.AddParagraph("Pending edit");
            WordTableOfContent regenerated = source.RegenerateTableOfContent();
            regenerated.Text = "Contents for the fixture";
            source.AddSection();
            source.AddParagraph("Second new heading").Style = WordParagraphStyles.Heading1;
            held.Text = "Retained body edit";
            source.DocumentVariables["SplitDraft"] = "Pending";
            source.AutoUpdateToc = true;

            IReadOnlyList<WordDocument> pieces = source.SplitBySection();
            try {
                Assert.Empty(source.OpenXmlSdkFallbacks);
                Assert.Equal(2, pieces.Count);
                using var first = new MemoryStream(pieces[0].ToBytes());
                using WordDocument reopened = WordDocument.Load(first);
                Assert.Equal("Pending", reopened.DocumentVariables["SplitDraft"]);
                Assert.Equal("Contents for the fixture", reopened.TableOfContent!.Text);
                var toc = reopened.TableOfContent.SdtNode;
                var following = toc.NextSibling;
                Assert.Equal("Retained body edit", following.InnerText);
                Assert.Contains(pieces[1].Paragraphs, paragraph => paragraph.Text == "Second new heading");
                Assert.Empty(reopened.OpenXmlSdkFallbacks);
            } finally {
                foreach (WordDocument piece in pieces) piece.Dispose();
            }
        }
    }
}
