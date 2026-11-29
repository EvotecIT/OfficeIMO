using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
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
