using System.Text;
using DocumentFormat.OpenXml.Drawing;
using OfficeIMO.Word;
using Xunit;
using Path = System.IO.Path;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains bookmark tests.
    /// </summary>
    public partial class Word {
        [Fact]
        public void BookmarksAndFieldsInNestedTablesAreListedOnce() {
            using WordDocument document = WordDocument.Create();
            Fill(document.AddTable(1, 2));
            Fill(document.Sections[0].PageSetup.Header.AddTable(1, 2));

            string[] names = { "Outer", "Middle", "Inner", "Second" };
            Assert.Equal(names, document.Sections[0].Fields.Select(field => names.Single(name => field.Field.Contains(name, StringComparison.Ordinal))));
            Assert.Equal(names, document.Sections[0].Headers.Default!.Fields.Select(field => names.Single(name => field.Field.Contains(name, StringComparison.Ordinal))));
            Assert.Equal(names.Concat(names), document.Sections[0].Bookmarks.Select(bookmark => bookmark.Name));

            static void Fill(WordTable outer) {
                Mark(outer, "Outer");
                WordTable middle = outer.Rows[0].Cells[0].AddTable(1, 1);
                Mark(middle, "Middle");
                Mark(middle.Rows[0].Cells[0].AddTable(1, 1), "Inner");
                Mark(outer.Rows[0].Cells[1].AddTable(1, 1), "Second");
            }

            static void Mark(WordTable table, string name) {
                table.Rows[0].Cells[0].Paragraphs[0].AddBookmark(name);
                table.Rows[0].Cells[0].Paragraphs[0].AddField(WordFieldType.DocProperty, parameters: new List<string> { name });
            }
        }

        [Fact]
        public void ABookmarkGoesAroundTheTextItIsAddedTo() {
            using WordDocument document = WordDocument.Create();
            WordParagraph line = document.AddParagraph("The boat ");
            WordBookmark boat = line.AddText("Osprey").AddBookmark("Boat");
            line.AddText(" is ready.");
            WordBookmark place = document.AddParagraph().AddBookmark("Place");
            place.Paragraph.AddText("Later text");
            WordField reference = document.AddParagraph("First: ").AddCrossReference("Boat", WordCrossReferenceType.Bookmark);

            document.UpdateFields();
            Assert.Equal(("Osprey", "", "Osprey"), (boat.Text, place.Text, reference.Text));
            WordParagraph whole = document.AddParagraph();
            whole.AddText("Two ").Bold();
            whole.AddText("runs");
            Assert.Equal("Two runs", whole.AddBookmark("Whole").Text);
            boat.Text = "Heron";
            document.UpdateFields();

            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal("The boat Heron is ready.", string.Concat(saved.Paragraphs.TakeWhile(run => !run.Text.StartsWith("Later", StringComparison.Ordinal)).Select(run => run.Text)));
            Assert.Equal("Heron", saved.Bookmarks.Single(bookmark => bookmark.Name == "Boat").Text);
            Assert.Equal("Heron", saved.Fields.Single().Text);
            Assert.Empty(saved.ValidateDocument());
        }

        [Theory]
        [InlineData("Two ")]
        [InlineData("")]
        [InlineData("One\ttwo ")]
        public void ABookmarkOnANewParagraphCoversTheRunsAddedSince(string start) {
            using WordDocument document = WordDocument.Create();
            WordParagraph[] paragraphs = { document.AddParagraph(start), document.Sections[0].AddParagraph(start), document.PageSetup.Header.AddParagraph(start),
                document.AddTable(1, 1).Rows[0].Cells[0].AddParagraph(start), document.AddParagraph("Before").AddParagraph(start) };
            foreach (WordParagraph paragraph in paragraphs) {
                WordParagraph added = paragraph.AddText("runs");
                Assert.Equal("runs", added.AddBookmark("Run").Text);
                Assert.Equal(start + "runs", paragraph.AddBookmark("Whole").Text);
            }
        }

        [Fact]
        public void ABookmarkGoesAroundAnEquation() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            paragraph.AddEquation("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>");
            Assert.Equal("x", paragraph.AddBookmark("Equation").Text);
        }

        [Fact]
        public void Test_CreatingWordDocumentWithBookmarks() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithBookmarks.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                Assert.True(document.Bookmarks.Count == 0);
                Assert.True(document.Paragraphs.Count == 0);

                var bookmark = document.AddParagraph("Test 1").AddBookmark("Start").Paragraph;

                document.AddPageBreak();
                document.AddPageBreak();

                document.AddParagraph("Test 2").AddBookmark("Middle1");

                document.AddPageBreak();
                document.AddPageBreak();

                var bookmark1 = document.AddParagraph("Test 3").AddBookmark("Middle0").Paragraph;

                document.AddPageBreak();
                document.AddPageBreak();

                document.AddParagraph("Test 4").AddBookmark("EndOfDocument");

                Assert.True(document.Bookmarks.Count == 4);
                Assert.True(document.Paragraphs.Count == 14);

                Assert.True(document.Bookmarks[0].Name == "Start");
                Assert.True(document.Bookmarks[1].Name == "Middle1");
                Assert.True(document.Bookmarks[2].Name == "Middle0");
                Assert.True(document.Bookmarks[3].Name == "EndOfDocument");

                Assert.True(bookmark.Bookmark!.Name == "Start");

                Assert.True(bookmark1.Bookmark!.Name == "Middle0");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Bookmarks.Count == 4);
                Assert.True(document.Paragraphs.Count == 14);

                Assert.True(document.Bookmarks[0].Name == "Start");
                Assert.True(document.Bookmarks[1].Name == "Middle1");
                Assert.True(document.Bookmarks[2].Name == "Middle0");
                Assert.True(document.Bookmarks[3].Name == "EndOfDocument");

                //document.Bookmarks[3].Remove();


                document.AddParagraph("Test 5").AddBookmark("EndofEnds");

                Assert.True(document.Bookmarks[0].Name == "Start");
                Assert.True(document.Bookmarks[1].Name == "Middle1");
                Assert.True(document.Bookmarks[2].Name == "Middle0");
                Assert.True(document.Bookmarks[3].Name == "EndOfDocument");
                Assert.True(document.Bookmarks[4].Name == "EndofEnds");

                Assert.True(document.ParagraphsBookmarks[0].Bookmark!.Name == "Start");
                Assert.True(document.ParagraphsBookmarks[1].Bookmark!.Name == "Middle1");
                Assert.True(document.ParagraphsBookmarks[2].Bookmark!.Name == "Middle0");
                Assert.True(document.ParagraphsBookmarks[3].Bookmark!.Name == "EndOfDocument");
                Assert.True(document.ParagraphsBookmarks[4].Bookmark!.Name == "EndofEnds");

                Assert.True(document.Bookmarks.Count == 5);
                Assert.True(document.Paragraphs.Count == 16);

                document.ParagraphsBookmarks[2].Bookmark!.Name = "Middle6";
                document.Bookmarks[1].Name = "MiddleDocument";

                document.Save();
            }


            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Bookmarks.Count == 5);
                Assert.True(document.Paragraphs.Count == 16);
                Assert.True(document.ParagraphsBookmarks[0].Bookmark!.Name == "Start");
                Assert.True(document.ParagraphsBookmarks[1].Bookmark!.Name == "MiddleDocument");
                Assert.True(document.ParagraphsBookmarks[2].Bookmark!.Name == "Middle6");
                Assert.True(document.ParagraphsBookmarks[3].Bookmark!.Name == "EndOfDocument");
                Assert.True(document.ParagraphsBookmarks[4].Bookmark!.Name == "EndofEnds");

                document.AddBookmark("Add bookmark straight to document. This shouldn't throw");

                Assert.True(document.Bookmarks.Count == 6);
                Assert.True(document.Paragraphs.Count == 17);
                document.Save();
            }
        }
    }
}
