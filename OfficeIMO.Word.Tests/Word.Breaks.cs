using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_BasicWordWithBreaks() {
            var filePath = Path.Combine(_directoryWithFiles, "BasicWordWithBreaks.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph1 = document.AddParagraph("Adding paragraph1 with some text and pressing ENTER");
                var paragraph2 = document.AddParagraph("Adding paragraph2 with some text and pressing SHIFT+ENTER");
                paragraph2.AddBreak();
                paragraph2.AddText("Continue1");
                paragraph2.AddBreak();
                paragraph2.AddText("Continue2");
                paragraph2.AddText(" Continue3");

                Assert.True(document.Paragraphs[0].Text == "Adding paragraph1 with some text and pressing ENTER");
                Assert.True(document.Paragraphs[1].Text == "Adding paragraph2 with some text and pressing SHIFT+ENTER");
                Assert.True(document.Paragraphs[2].IsBreak);
                Assert.True(document.Paragraphs[3].Text == "Continue1");

                Assert.True(document.Paragraphs.Count == 7);
                Assert.True(document.Breaks.Count == 2);
                Assert.True(document.ParagraphsPageBreaks.Count == 0);

                document.Breaks[0].Remove(); // removes break before continue1

                Assert.True(document.Paragraphs.Count == 6);
                Assert.True(document.Breaks.Count == 1);
                Assert.True(document.Sections[0].ParagraphsBreaks.Count == 1);
                Assert.True(document.ParagraphsPageBreaks.Count == 0);

                var paragraph3 = document.AddParagraph("Adding paragraph3 with some text and pressing ENTER");

                var paragraph4 = document.AddParagraph("Adding paragraph4 with some text and pressing SHIFT+ENTER");
                paragraph4.AddBreak();

                Assert.True(document.Paragraphs.Count == 9);
                Assert.True(document.Breaks.Count == 2);
                Assert.True(document.ParagraphsPageBreaks.Count == 0);
                Assert.True(document.ParagraphsBreaks.Count == 2);

                Assert.True(document.Paragraphs[0].Text == "Adding paragraph1 with some text and pressing ENTER");
                Assert.True(document.Paragraphs[1].Text == "Adding paragraph2 with some text and pressing SHIFT+ENTER");
                Assert.True(document.Paragraphs[2].IsBreak == false);
                Assert.True(document.Paragraphs[2].Text == "Continue1");
                Assert.True(document.Paragraphs[3].IsBreak);
                Assert.True(document.Paragraphs[4].Text == "Continue2");
                Assert.True(document.Paragraphs[5].Text == " Continue3");

                Assert.True(document.Sections[0].Paragraphs.Count == 9);
                Assert.True(document.Sections[0].Breaks.Count == 2);
                Assert.True(document.Sections[0].ParagraphsBreaks.Count == 2);
                Assert.True(document.Sections[0].ParagraphsPageBreaks.Count == 0);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Paragraphs[0].Text == "Adding paragraph1 with some text and pressing ENTER");
                Assert.True(document.Paragraphs[1].Text == "Adding paragraph2 with some text and pressing SHIFT+ENTER");
                Assert.True(document.Paragraphs[2].IsBreak == false);
                Assert.True(document.Paragraphs[2].Text == "Continue1");
                Assert.True(document.Paragraphs[3].IsBreak);
                Assert.True(document.Paragraphs[4].Text == "Continue2");
                Assert.True(document.Paragraphs[5].Text == " Continue3");
                Assert.True(document.Paragraphs[6].Text == "Adding paragraph3 with some text and pressing ENTER");
                Assert.True(document.Paragraphs[7].Text == "Adding paragraph4 with some text and pressing SHIFT+ENTER");
                Assert.True(document.Paragraphs[8].IsBreak);

                Assert.True(document.Paragraphs.Count == 9);
                Assert.True(document.Breaks.Count == 2);
                Assert.True(document.ParagraphsPageBreaks.Count == 0);

                var paragraph4 = document.AddParagraph("Adding paragraph4 with some text and pressing SHIFT+ENTER");
                paragraph4.AddBreak();

                var paragraph5 = document.AddParagraph("Adding paragraph5 with some text and pressing SHIFT+ENTER");
                paragraph5.AddBreak();

                Assert.True(document.Paragraphs.Count == 13);
                Assert.True(document.Breaks.Count == 4);
                Assert.True(document.ParagraphsBreaks.Count == 4);
                Assert.True(document.ParagraphsPageBreaks.Count == 0);

                var paragraph6 = document.AddParagraph("Adding paragraph6 with some text and different break");
                paragraph6.AddBreak(WordBreakType.TextWrapping);

                var paragraph7 = document.AddParagraph("Adding paragraph7 with some text and different break");
                paragraph7.AddBreak(WordBreakType.Column);

                var paragraph8 = document.AddParagraph("Adding paragraph8 with some text and different break");
                paragraph8.AddBreak(WordBreakType.Page);

                Assert.True(document.Paragraphs.Count == 19);
                Assert.True(document.Breaks.Count == 7);
                Assert.True(document.ParagraphsBreaks.Count == 7);
                Assert.True(document.ParagraphsPageBreaks.Count == 1);

                Assert.True(document.Sections[0].Paragraphs.Count == 19);
                Assert.True(document.Sections[0].Breaks.Count == 7);
                Assert.True(document.Sections[0].ParagraphsPageBreaks.Count == 1);
                Assert.True(document.Sections[0].ParagraphsBreaks.Count == 7);

                document.Save();
            }
        }

        [Fact]
        public void Test_ParagraphText_SkipsDeletedAndMovedFromRevisionRuns() {
            var filePath = Path.Combine(_directoryWithFiles, "ParagraphTextFinalRevisionView.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph paragraph = document.AddParagraph();
                var contentControl = new SdtRun(
                    new SdtContentRun(
                        new Run(new Text("Visible ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new DeletedRun(new Run(new Text("Deleted "))) { Id = "1", Author = "OfficeIMO Tests", Date = DateTime.UtcNow },
                    new MoveFromRun(new Run(new Text("MovedFrom "))) { Id = "2", Author = "OfficeIMO Tests", Date = DateTime.UtcNow },
                    new InsertedRun(new Run(new Text("Inserted ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve })) { Id = "3", Author = "OfficeIMO Tests", Date = DateTime.UtcNow },
                        new MoveToRun(new Run(new Text("MovedTo"))) { Id = "4", Author = "OfficeIMO Tests", Date = DateTime.UtcNow }));
                paragraph.Edit(p => p.Append(contentControl));

                var contentControlParagraph = WordParagraph.WrapContentControl(document, paragraph.ParagraphNode,
                    paragraph.ParagraphNode.Child(WordXml.W, "sdt"));
                Assert.Equal("Visible Inserted MovedTo", contentControlParagraph.Text);
            }
        }

        [Fact]
        public void Test_BasicWordWithDifferentBreaks() {
            var filePath = Path.Combine(_directoryWithFiles, "BasicWordWithBreaksDifferent.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Basic paragraph - Page 4");
                paragraph.ParagraphAlignment = WordParagraphAlignment.Center;
                paragraph.Color = OfficeIMO.OfficeColor.Blue;
                paragraph.AddText(" This is continutation in the same line");
                paragraph.AddBreak(WordBreakType.TextWrapping);
                paragraph.AddText(" This is continuation, in another line").SetUnderline(WordUnderlineStyle.Double).SetFontSize(global::OfficeIMO.OfficeLength.Points(15)).SetColor(Color.Yellow).SetHighlight(WordHighlightColor.DarkGreen);

                var paragraph1 = document.AddParagraph("Here's another paragraph ").AddText(" which continues here, but will continue in another line ").AddBreak(WordBreakType.TextWrapping).AddText("to confirm that breaks with TextWrapping is working properly");

                Assert.True(paragraph.Color == OfficeIMO.OfficeColor.Blue);
                Assert.True(document.Paragraphs[0].Color == OfficeIMO.OfficeColor.Blue);
                Assert.True(document.Paragraphs[1].Color == null);
                Assert.True(document.Paragraphs[2].IsBreak == true);
                  Assert.True(document.Paragraphs[2].Break!.BreakType == WordBreakType.TextWrapping);
                Assert.True(document.Sections.Count == 1);
                Assert.True(document.Sections[0].Paragraphs.Count == 8);

                document.Save();
            }
        }

        [Fact]
        public void Test_RemoveMultipleBreaks() {
            var filePath = Path.Combine(_directoryWithFiles, "RemoveMultipleBreaks.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph1 = document.AddParagraph("Paragraph 1");
                var paragraph2 = document.AddParagraph("Paragraph 2");
                paragraph2.AddBreak();
                paragraph2.AddText("After Break 1");
                paragraph2.AddBreak();
                paragraph2.AddText("After Break 2");

                Assert.Equal(6, document.Paragraphs.Count);
                Assert.Equal(2, document.Breaks.Count);

                document.Breaks[0].Remove();

                Assert.Equal(5, document.Paragraphs.Count);
                Assert.Equal("After Break 1", document.Paragraphs[2].Text);

                document.Breaks[0].Remove();

                Assert.Equal(4, document.Paragraphs.Count);
                Assert.Equal("After Break 2", document.Paragraphs[3].Text);

                document.Save();
            }
        }
    }
}
