using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {

        [Fact]
        public void Test_AddHyperlink_InvalidTextThrows() {
            using var document = WordDocument.Create();
            Assert.Equal("text", Assert.Throws<ArgumentNullException>(() => document.AddHyperlink(null!, new Uri("https://example.com")).Paragraph).ParamName);
            Assert.Throws<ArgumentException>(() => document.AddHyperlink(string.Empty, new Uri("https://example.com")).Paragraph);
            Assert.Throws<ArgumentException>(() => document.AddHyperlink(" ", new Uri("https://example.com")).Paragraph);
            Assert.Equal("text", Assert.Throws<ArgumentNullException>(() => document.AddBookmarkLink(null!, "Bookmark").Paragraph).ParamName);
            Assert.Throws<ArgumentException>(() => document.AddBookmarkLink(string.Empty, "Bookmark").Paragraph);
            Assert.Throws<ArgumentException>(() => document.AddBookmarkLink(" ", "Bookmark").Paragraph);
        }

        [Fact]
        public void Test_AddHyperlink_InvalidUriOrBookmarkThrows() {
            using var document = WordDocument.Create();
            Assert.Equal("uri", Assert.Throws<ArgumentNullException>(() => document.AddHyperlink("Test", (Uri)null!).Paragraph).ParamName);
            Assert.Equal("bookmarkName", Assert.Throws<ArgumentNullException>(() => document.AddBookmarkLink("Test", (string)null!).Paragraph).ParamName);
            Assert.Throws<ArgumentException>(() => document.AddBookmarkLink("Test", string.Empty).Paragraph);
            Assert.Throws<ArgumentException>(() => document.AddBookmarkLink("Test", " ").Paragraph);
        }
    }
}
