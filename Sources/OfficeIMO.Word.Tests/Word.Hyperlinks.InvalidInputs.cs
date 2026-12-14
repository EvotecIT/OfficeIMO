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
            Assert.Equal("text", Assert.Throws<ArgumentNullException>(() => document.AddHyperlink(null!, "Bookmark").Paragraph).ParamName);
            Assert.Throws<ArgumentException>(() => document.AddHyperlink(string.Empty, "Bookmark").Paragraph);
            Assert.Throws<ArgumentException>(() => document.AddHyperlink(" ", "Bookmark").Paragraph);
        }

        [Fact]
        public void Test_AddHyperlink_InvalidUriOrAnchorThrows() {
            using var document = WordDocument.Create();
            Assert.Throws<ArgumentException>(() => document.AddHyperlink("Test", (Uri)null!).Paragraph);
            Assert.Equal("anchor", Assert.Throws<ArgumentNullException>(() => document.AddHyperlink("Test", (string)null!).Paragraph).ParamName);
            Assert.Throws<ArgumentException>(() => document.AddHyperlink("Test", string.Empty).Paragraph);
            Assert.Throws<ArgumentException>(() => document.AddHyperlink("Test", " ").Paragraph);
        }
    }
}
