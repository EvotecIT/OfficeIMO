using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingThaiLaoLineBreakingTests {
    [Theory]
    [InlineData("ช้างกินกล้วย", 4, 7)]
    [InlineData("แมวกินปลา", 3, 6)]
    [InlineData("แมวใปลา", 3)]
    [InlineData("เด็กๆกินปลา", 5, 8)]
    [InlineData("ເຈົ້າກຳລັງອ່ານປຶ້ມ", 5, 10, 14)]
    [InlineData("ແມວກິນປາ", 3, 6)]
    [InlineData("ແມວໃປາ", 3)]
    [InlineData("ແມວໆກິນປາ", 4, 7)]
    [InlineData("ຂ້ອຍກິນເຂົ້າແລ້ວ", 4, 12)]
    public void AddsDictionaryBreaksAtThaiAndLaoWordBoundaries(string text, params int[] expected) {
        Assert.Equal(expected, OfficeTextLineBreaks.GetBreakPositions(text));
        Assert.Empty(OfficeTextLineBreaks.GetBreakPositions(text, allowCjkBreaks: false));
    }

    [Theory]
    [InlineData("ខ្ញុំស្រឡាញ់ភាសាខ្មែរ", "ខ្ញុំ|ស្រឡាញ់|ភាសាខ្មែរ")]
    [InlineData("ប្រទេសកម្ពុជា", "ប្រទេស|កម្ពុជា")]
    [InlineData("မြန်မာနိုင်ငံသည်", "မြန်မာနိုင်ငံ|သည်")]
    [InlineData("မင်္ဂလာပါ", "မင်္ဂလာ|ပါ")]
    public void BreaksKhmerAndBurmeseBetweenWordsAndNeverInsideSyllables(string text, string words) {
        var expected = new List<int>();
        foreach (string word in words.Split('|')) expected.Add((expected.Count == 0 ? 0 : expected[expected.Count - 1]) + word.Length);
        expected.RemoveAt(expected.Count - 1);
        Assert.Equal(expected, OfficeTextLineBreaks.GetBreakPositions(text));
    }

    [Fact]
    public void KeepsThaiAndLaoBreaksInUtf16OrderBesideExplicitBreaks() {
        const string text = "😀 ช้างกินกล้วย ແມວກິນປາ";
        Assert.Equal(new[] { 3, 7, 10, 16, 19, 22 }, OfficeTextLineBreaks.GetBreakPositions(text));
    }

    [Theory]
    [InlineData("กข้")]
    [InlineData("ກຂ້")]
    public void OversizedDictionaryRunUsesTheUntailoredSaFallback(string syllables) {
        string run = string.Concat(Enumerable.Repeat(syllables, OfficeSaLineBreaks.MaximumRunLength / syllables.Length + 1));
        Assert.Empty(OfficeTextLineBreaks.GetBreakPositions(run));
    }
}
