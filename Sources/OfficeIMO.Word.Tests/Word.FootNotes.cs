using System.Text;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using SemanticComparison;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public partial class Word {

        [Fact]
        public void Test_CreatingWordWithFootNotes() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "FootNotesEndNotes.docx"))) {
                Assert.True(document.Paragraphs.Count == 0);
                Assert.True(document.Sections.Count == 1);
                Assert.True(document.Fields.Count == 0);
                Assert.True(document.Hyperlinks.Count == 0);
                Assert.True(document.ParagraphsHyperlinks.Count == 0);
                Assert.True(document.Bookmarks.Count == 0);

                var paragraph = document.AddParagraph("Basic paragraph");
                paragraph.Alignment = OfficeAlignment.Center;

                document.AddParagraph("This is my text").AddFootnote("This is a footnote to my text").Paragraph.AddText(" continuing").AddFootnote("2nd footnote!");

                Assert.True(document.Footnotes.Count == 2);
                Assert.True(document.Sections[0].Footnotes.Count == 2);
                Assert.True(document.Sections[0].Endnotes.Count == 0);


                var lastFootNoteParagraph = document.AddParagraph("Another paragraph").AddFootnote("more footnotes!").Paragraph
                    .AddText(" more within paragraph").AddFootnote("4th footnote!").Paragraph;

                Assert.True(document.Footnotes.Count == 4);
                Assert.True(document.Sections[0].Footnotes.Count == 4);
                Assert.True(document.Sections[0].Endnotes.Count == 0);

                Assert.True(lastFootNoteParagraph.IsFootnote == true);

                var footNote = lastFootNoteParagraph.Footnote;
                Assert.NotNull(footNote);
                var footNoteParagraphs = footNote!.Paragraphs;
                Assert.NotNull(footNoteParagraphs);

                Assert.True(footNoteParagraphs!.Count == 2);

                Assert.NotNull(footNote.ParentParagraph);
                Assert.True(footNote.ParentParagraph!.Text == " more within paragraph");
                Assert.True(footNoteParagraphs[1].Text == "4th footnote!");


                var thirdFootNote = document.Footnotes[3];
                Assert.NotNull(thirdFootNote.ParentParagraph);
                Assert.True(thirdFootNote.ParentParagraph!.Text == " more within paragraph");
                var thirdFootNoteParagraphs = thirdFootNote.Paragraphs;
                Assert.NotNull(thirdFootNoteParagraphs);
                Assert.True(thirdFootNoteParagraphs![1].Text == "4th footnote!");

                Assert.True(thirdFootNoteParagraphs[1].Bold == false);

                // lets make bold that footnote
                footNoteParagraphs[1].Bold = true;

                Assert.True(footNoteParagraphs[1].Bold == true);
                Assert.True(thirdFootNoteParagraphs[1].Bold == true);

                document.AddParagraph("Testing endnote - 1").AddEndnote("Test end note 1");

                Assert.True(document.Endnotes.Count == 1);
                Assert.True(document.Footnotes.Count == 4);
                Assert.True(document.Sections[0].Footnotes.Count == 4);
                Assert.True(document.Sections[0].Endnotes.Count == 1);

                document.AddParagraph("Test 1");

                document.AddSection();

                document.AddParagraph("Testing endnote - 2").AddEndnote("Test end note 2");

                Assert.True(document.Endnotes.Count == 2);
                Assert.True(document.Footnotes.Count == 4);
                Assert.True(document.Sections[0].Footnotes.Count == 4);
                Assert.True(document.Sections[0].Endnotes.Count == 1);
                Assert.True(document.Sections[1].Endnotes.Count == 1);


                document.AddParagraph("Another paragraph 1").AddFootnote("more footnotes 2!");

                Assert.True(document.Endnotes.Count == 2);
                Assert.True(document.Footnotes.Count == 5);
                Assert.True(document.Sections[0].Footnotes.Count == 4);
                Assert.True(document.Sections[1].Footnotes.Count == 1);
                Assert.True(document.Sections[0].Endnotes.Count == 1);
                Assert.True(document.Sections[1].Endnotes.Count == 1);

                document.Footnotes[1].Remove();

                Assert.True(document.Endnotes.Count == 2);
                Assert.True(document.Footnotes.Count == 4);
                Assert.True(document.Sections[0].Footnotes.Count == 3);
                Assert.True(document.Sections[1].Footnotes.Count == 1);
                Assert.True(document.Sections[0].Endnotes.Count == 1);
                Assert.True(document.Sections[1].Endnotes.Count == 1);

                document.Save();

                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "FootNotesEndNotes.docx"))) {
                Assert.True(document.Endnotes.Count == 2);
                Assert.True(document.Footnotes.Count == 4);
                Assert.True(document.Sections[0].Footnotes.Count == 3);
                Assert.True(document.Sections[1].Footnotes.Count == 1);
                Assert.True(document.Sections[0].Endnotes.Count == 1);
                Assert.True(document.Sections[1].Endnotes.Count == 1);

                document.AddParagraph("This is my text").AddFootnote("This is a footnote to my text").Paragraph.AddText(" continuing").AddFootnote("2nd footnote!");

                Assert.True(document.Endnotes.Count == 2);
                Assert.True(document.Footnotes.Count == 6);
                Assert.True(document.Sections[0].Footnotes.Count == 3);
                Assert.True(document.Sections[1].Footnotes.Count == 3);
                Assert.True(document.Sections[0].Endnotes.Count == 1);
                Assert.True(document.Sections[1].Endnotes.Count == 1);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "FootNotesEndNotes.docx"))) {

                Assert.True(document.Endnotes.Count == 2);
                Assert.True(document.Footnotes.Count == 6);
                Assert.True(document.Sections[0].Footnotes.Count == 3);
                Assert.True(document.Sections[1].Footnotes.Count == 3);
                Assert.True(document.Sections[0].Endnotes.Count == 1);
                Assert.True(document.Sections[1].Endnotes.Count == 1);

                document.Save();
            }
        }

        [Fact]
        public void Test_LoadingWordWithFootNotesAndEndNotes() {
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "DocumentWithFootNotes.docx"))) {

                Assert.True(document.Endnotes.Count >= 2);
                Assert.True(document.Footnotes.Count >= 3);
                Assert.True(document.Sections[0].Footnotes.Count >= 3);
                Assert.True(document.Sections[0].Endnotes.Count >= 2);

                document.AddParagraph("This is my text").AddFootnote("This is a footnote to my text").Paragraph.AddText(" continuing").AddFootnote("2nd footnote!");

                Assert.True(document.Endnotes.Count >= 2);
                Assert.True(document.Footnotes.Count >= 5);
                Assert.True(document.Sections[0].Footnotes.Count >= 5);
                Assert.True(document.Sections[0].Endnotes.Count >= 2);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "DocumentWithFootNotes.docx"))) {
                Assert.True(document.Endnotes.Count >= 2);
                Assert.True(document.Footnotes.Count >= 5);
                Assert.True(document.Sections[0].Footnotes.Count >= 5);
                Assert.True(document.Sections[0].Endnotes.Count >= 2);

            }
        }


        [Fact]
        public void Test_LoadingEmptyWordAndAddingFootNotesEndNotes() {
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "EmptyDocument.docx"))) {
                Assert.True(document.Endnotes.Count == 0);
                Assert.True(document.Footnotes.Count == 0);
                Assert.True(document.Sections[0].Footnotes.Count == 0);
                Assert.True(document.Sections[0].Endnotes.Count == 0);

                document.AddParagraph("This is my text").AddFootnote("This is a footnote to my text").Paragraph.AddText(" continuing").AddFootnote("2nd footnote!");

                Assert.True(document.Endnotes.Count == 0);
                Assert.True(document.Footnotes.Count == 2);
                Assert.True(document.Sections[0].Footnotes.Count == 2);
                Assert.True(document.Sections[0].Endnotes.Count == 0);

                document.AddParagraph("Testing endnote - 2").AddEndnote("Test end note 2");

                Assert.True(document.Endnotes.Count == 1);
                Assert.True(document.Footnotes.Count == 2);
                Assert.True(document.Sections[0].Footnotes.Count == 2);
                Assert.True(document.Sections[0].Endnotes.Count == 1);

                var filePath = Path.Combine(_directoryWithFiles, "DocumentWithFootNotes1.docx");

                document.Save(filePath);
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "DocumentWithFootNotes1.docx"))) {
                Assert.True(document.Endnotes.Count == 1);
                Assert.True(document.Footnotes.Count == 2);
                Assert.True(document.Sections[0].Footnotes.Count == 2);
                Assert.True(document.Sections[0].Endnotes.Count == 1);

                document.Save();
            }
        }

        [Fact]
        public void Test_FootnoteNumberingAcrossSections() {
            string filePath = Path.Combine(_directoryWithFiles, "FootnoteNumberingSections.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddFootnoteProperties(restartNumbering: WordNoteNumberRestart.EachSection);

                document.AddParagraph("Section1").AddFootnote("fn1");
                document.AddSection();
                document.Sections[1].AddParagraph("Section2").AddFootnote("fn2");

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(2, document.Footnotes.Count);
                Assert.Null(WordPartXml.SectionProperties(document.Sections[1]).GetFirstChild<FootnoteProperties>()?.NumberingRestart);
            }
        }
    }
}
