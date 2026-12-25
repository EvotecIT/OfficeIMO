using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Darker and lighter theme colours match the values Word saves next to them.</summary>
public class WordThemeColorShades {
    [Theory]
    [InlineData("4472C4", null, "BF", "2F5496")]
    [InlineData("4472C4", null, "7F", "1F3763")]
    [InlineData("4472C4", "99", null, "8EAADB")]
    [InlineData("4472C4", "33", null, "D9E2F3")]
    [InlineData("FFFFFF", null, "D9", "D9D9D9")]
    [InlineData("000000", "80", null, "7F7F7F")]
    public void ShadeAndTintGiveTheColourWordSaves(string accent, string? tint, string? shade, string saved) {
        OfficeColor actual = WordRunFormatting.ApplyWordThemeTransforms(OfficeColor.Parse("#" + accent), tint, shade);
        OfficeColor expected = OfficeColor.Parse("#" + saved);

        // Word rounds through whole numbers, so a channel can be one off.
        Assert.InRange(actual.R - expected.R, -1, 1);
        Assert.InRange(actual.G - expected.G, -1, 1);
        Assert.InRange(actual.B - expected.B, -1, 1);
    }
}
