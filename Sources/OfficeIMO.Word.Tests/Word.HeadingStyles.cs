using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(1, WordParagraphStyle.Heading1)]
    [InlineData(2, WordParagraphStyle.Heading2)]
    [InlineData(3, WordParagraphStyle.Heading3)]
    [InlineData(4, WordParagraphStyle.Heading4)]
    [InlineData(5, WordParagraphStyle.Heading5)]
    [InlineData(6, WordParagraphStyle.Heading6)]
    [InlineData(7, WordParagraphStyle.Heading7)]
    [InlineData(8, WordParagraphStyle.Heading8)]
    [InlineData(9, WordParagraphStyle.Heading9)]
    [InlineData(0, WordParagraphStyle.Heading1)]
    public void Test_GetHeadingStyleForLevel(int level, WordParagraphStyle expected) {
        var style = WordHeadingStyleMapper.GetHeadingStyleForLevel(level);
        Assert.Equal(expected, style);
    }

    [Theory]
    [InlineData(WordParagraphStyle.Heading1, 1)]
    [InlineData(WordParagraphStyle.Heading2, 2)]
    [InlineData(WordParagraphStyle.Heading3, 3)]
    [InlineData(WordParagraphStyle.Heading4, 4)]
    [InlineData(WordParagraphStyle.Heading5, 5)]
    [InlineData(WordParagraphStyle.Heading6, 6)]
    [InlineData(WordParagraphStyle.Heading7, 7)]
    [InlineData(WordParagraphStyle.Heading8, 8)]
    [InlineData(WordParagraphStyle.Heading9, 9)]
    [InlineData(WordParagraphStyle.Normal, 0)]
    public void Test_GetLevelForHeadingStyle(WordParagraphStyle style, int expected) {
        var level = WordHeadingStyleMapper.GetLevelForHeadingStyle(style);
        Assert.Equal(expected, level);
    }
}
