using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void RemovedListLevelDoesNotEditItsReplacementAtTheSameIndex() {
            using var document = WordDocument.Create();
            WordList list = document.AddList(WordListStyle.Numbered);
            list.AddItem("One");
            WordListNumbering numbering = list.Numbering;
            WordListLevel removed = numbering.Levels[0];
            numbering.RemoveAllLevels();
            WordListLevel replacement = numbering.AddLevel(new WordListLevel(WordListLevelKind.Decimal));
            replacement.LevelText = "New";

            removed.LevelText = "Wrong";

            Assert.Equal("New", Assert.Single(numbering.Levels).LevelText);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RetainedNumberingAndLevelsAreReadableAfterDisposal(bool accessTables) {
            WordListNumbering numbering;
            WordListLevel level;
            string expected;
            using (var document = WordDocument.Create()) {
                WordList list = document.AddList(WordListStyle.Numbered);
                list.AddItem("One");
                if (accessTables) _ = document.Tables;
                numbering = list.Numbering;
                level = numbering.Levels[0];
                expected = level.LevelText;
            }

            Assert.NotEmpty(numbering.Levels);
            Assert.Equal(0, level.LevelIndex);
            Assert.Equal(expected, level.LevelText);
        }

        [Fact]
        public void Test_ConvertBulletToNumbered() {
            var filePath = Path.Combine(_directoryWithFiles, "ConvertBulletToNumbered.docx");
            int indent;
            using (var document = WordDocument.Create(filePath)) {
                var list = document.AddList(WordListStyle.Bulleted);
                list.AddItem("One");
                list.AddItem("Two");
                indent = checked((int)(list.Numbering.Levels.First().IndentationLeft.ToTwips()));
                list.ConvertToNumbered();
                Assert.Equal(NumberFormatValues.Decimal, list.Numbering!.Levels.First().ReadOpenXmlLevel().NumberingFormat!.Val!.Value);
                Assert.Equal(indent, checked((int)(list.Numbering.Levels.First().IndentationLeft.ToTwips())));
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var paragraph = document.Paragraphs.FirstOrDefault();
                Assert.NotNull(paragraph);
                var list = document.Lists.First();
                Assert.Equal(new[] { "One", "Two" }, list.ListItems.Select(i => i.Text).ToArray());
                Assert.NotNull(list.Numbering);
                Assert.Equal(NumberFormatValues.Decimal, list.Numbering!.Levels.First().ReadOpenXmlLevel().NumberingFormat!.Val!.Value);
                Assert.Equal(indent, checked((int)(list.Numbering.Levels.First().IndentationLeft.ToTwips())));
            }
        }

        [Fact]
        public void Test_ConvertNumberedToBullet() {
            var filePath = Path.Combine(_directoryWithFiles, "ConvertNumberedToBullet.docx");
            int indent;
            using (var document = WordDocument.Create(filePath)) {
                document.AddList(WordListStyle.Bulleted).AddItem("Separate list");
                var list = document.AddList(WordListStyle.Numbered);
                list.AddItem("One");
                list.AddItem("Two");
                indent = checked((int)(list.Numbering.Levels.First().IndentationLeft.ToTwips()));
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var list = document.Lists.Last();
                list.ConvertToBulleted();
                Assert.Equal(NumberFormatValues.Bullet, list.Numbering.Levels.First().ReadOpenXmlLevel().NumberingFormat!.Val!.Value);
                Assert.Equal(indent, checked((int)(list.Numbering.Levels.First().IndentationLeft.ToTwips())));
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var paragraph = document.Paragraphs.FirstOrDefault();
                Assert.NotNull(paragraph);
                var list = document.Lists.Last();
                Assert.Equal(new[] { "One", "Two" }, list.ListItems.Select(i => i.Text).ToArray());
                Assert.NotNull(list.Numbering);
                Assert.Equal(NumberFormatValues.Bullet, list.Numbering!.Levels.First().ReadOpenXmlLevel().NumberingFormat!.Val!.Value);
                Assert.Equal(indent, checked((int)(list.Numbering.Levels.First().IndentationLeft.ToTwips())));
            }
        }
    }
}
