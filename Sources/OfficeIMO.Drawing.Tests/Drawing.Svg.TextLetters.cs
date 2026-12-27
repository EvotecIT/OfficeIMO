using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void SvgReaderKeepsKerningBetweenLettersThatArePlacedOneByOne() {
        double whole = FirstLetterLeft(string.Empty);

        Assert.Equal(whole, FirstLetterLeft("dx='0 0 0 0 0 0'"), 3);
        Assert.Equal(whole, FirstLetterLeft("rotate='0'"), 3);

        static double FirstLetterLeft(string attribute) => ReadSvgLetters(
            "<text x='200' y='40' font-size='30' text-anchor='end' font-family='Letters' " + attribute + ">AVAVAV</text>",
            "RobotoFlex.ttf").Min(text => text.X);
    }

    [Theory]
    [InlineData("ltr", "ab \u05D0\u05D1\u05D2", "ab \u05D2\u05D1\u05D0")]
    [InlineData("rtl", "\u05D0\u05D1 cd", "cd \u05D1\u05D0")]
    public void SvgReaderPutsPlacedLettersInTheOrderTheyAreRead(string direction, string text, string leftToRight) {
        List<OfficeDrawingText> letters = ReadSvgLetters(
            "<text x='100' y='40' font-size='20' direction='" + direction + "' rotate='0'>" + text + "</text>", null);

        Assert.Equal(leftToRight, string.Concat(letters.OrderBy(letter => letter.X).Select(letter => letter.Text)));
    }

    [Fact]
    public void SvgReaderKeepsTheShapesOfJoinedLettersThatArePlacedOneByOne() {
        const string word = "\u0915\u094D\u0937\u0924\u094D\u0930\u093F\u092F";
        OfficeDrawingText whole = Assert.Single(Read(string.Empty));
        List<OfficeDrawingText> letters = Read("dx='0 0'");

        Assert.NotNull(whole.PreparedShaping);
        Assert.True(letters.Count > 1);
        Assert.All(letters, letter => Assert.NotNull(letter.PreparedShaping));
        Assert.Equal(word, string.Concat(letters.Select(letter => letter.Text)));
        Assert.Equal(whole.PreparedShaping!.Result.Glyphs.Select(glyph => glyph.GlyphId),
            letters.SelectMany(letter => letter.PreparedShaping!.Result.Glyphs).Select(glyph => glyph.GlyphId));

        static List<OfficeDrawingText> Read(string attribute) => ReadSvgLetters(
            "<text x='10' y='40' font-size='30' font-family='Letters' " + attribute + ">" + word + "</text>", "NotoSansDevanagari-Regular.ttf");
    }

    private static List<OfficeDrawingText> ReadSvgLetters(string content, string? font) {
        var options = new OfficeSvgDrawingReaderOptions();
        if (font != null) options.Fonts.Add("Letters", File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", font)));
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(
            "<svg xmlns='http://www.w3.org/2000/svg' width='300' height='80'>" + content + "</svg>"), options, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        return SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>().ToList();
    }
}
