using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_InsertParagraphAt() {
            string filePath = Path.Combine(_directoryWithFiles, "InsertParagraphAt.docx");
            using (var document = WordDocument.Create(filePath)) {
                document.AddParagraph("Paragraph 1");
                document.AddParagraph("Paragraph 2");
                document.AddParagraph("Paragraph 3");

                var newParagraph = new WordParagraph(document, true, false) { Text = "Inserted" };
                document.InsertParagraphAt(1, newParagraph);

                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var body = WordPartXml.Body(document);
                Assert.Equal("Paragraph 1", body.Elements<Paragraph>().ElementAt(0).InnerText);
                Assert.Equal("Inserted", body.Elements<Paragraph>().ElementAt(1).InnerText);
                Assert.Equal("Paragraph 2", body.Elements<Paragraph>().ElementAt(2).InnerText);
            }
        }

        [Fact]
        public void Test_InsertTableAfter() {
            string filePath = Path.Combine(_directoryWithFiles, "InsertTableAfter.docx");
            using (var document = WordDocument.Create(filePath)) {
                var p1 = document.AddParagraph("Before");
                document.AddParagraph("After");

                var table = document.CreateTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Test";

                document.InsertTableAfter(p1, table);
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                Assert.Single(document.Tables);
                Assert.Equal("Test", document.Tables[0].Rows[0].Cells[0].Paragraphs[0].Text);

                var body = WordPartXml.Body(document);
                Assert.IsType<Paragraph>(body.ChildElements[0]);
                Assert.IsType<Table>(body.ChildElements[1]);
                Assert.IsType<Paragraph>(body.ChildElements[2]);
            }
        }

        [Fact]
        public void Test_InsertTableAfterWithCellParagraphsAddedBeforeInsertion() {
            using var stream = new MemoryStream();
            using (var document = WordDocument.Create(stream)) {
                WordParagraph before = document.AddParagraph("Before");
                WordTable table = document.CreateTable(1, 2);
                table.Rows[0].Cells[0].AddParagraph("First", removeExistingParagraphs: true).Bold = true;
                table.Rows[0].Cells[1].AddParagraph("Second").SetItalic();
                document.InsertTableAfter(before, table);
                document.Save();
            }

            stream.Position = 0;
            using (var document = WordDocument.Load(stream)) {
                WordTableCell[] cells = document.Tables.Single().Rows[0].Cells.ToArray();
                WordParagraph first = Assert.Single(cells[0].Paragraphs);
                Assert.Equal("First", first.Text);
                Assert.True(first.Bold);
                Assert.Equal(new[] { "", "Second" }, cells[1].Paragraphs.Select(paragraph => paragraph.Text).ToArray());
                Assert.True(cells[1].Paragraphs[1].Italic);
            }
        }
    }
}
