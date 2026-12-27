using OfficeIMO.Word;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word ends a line at an optional hyphen that fits and shows it only there, also when the hyphen is a run of its own.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_LineEndsAtAnOptionalHyphen(bool separateRuns) {
        string runs = separateRuns ? "</w:r><w:r>" : string.Empty;
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:ind w:right=\"6900\"/></w:pPr><w:r><w:t xml:space=\"preserve\">Plain words then extra</w:t>" + runs +
            "<w:softHyphen/>" + runs + "<w:t>ordinary</w:t>" + runs + "<w:softHyphen/>" + runs + "<w:t>circumstances</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        string[] lines = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value) && letter.GlyphRectangle.Width > 0D)
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y)).OrderByDescending(line => line.Key)
            .Select(line => string.Concat(line.Select(letter => letter.Value)).Replace("\u00AD", "-")).ToArray();
        Assert.Equal(new[] { "Plainwordsthenextra-", "ordinarycircumstances" }, lines);
    }

    // Fonts draw a hyphen or an empty box for U+00AD, but Word draws nothing for an optional hyphen inside a line.
    [Theory]
    [InlineData("Courier New")]
    [InlineData("Unknown Hyphen Font")]
    public void SaveAsPdf_OptionalHyphenInsideALineDrawsNothing(string font) {
        Assert.Equal(Drawn("ab"), Drawn("a</w:t><w:softHyphen/><w:t>b"));

        string[] Drawn(string text) {
            using PdfPigDocument pdf = RenderTextFlow("<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>", MonospacedDefaults.Replace("Courier New", font));
            return pdf.GetPage(1).Letters.Select(letter => letter.Value + letter.StartBaseLine.X.ToString("0.0")).ToArray();
        }
    }

    // The large hyphen would pass the end of the line of 44 points, but the small letters and the hyphen after them stay before it.
    [Fact]
    public void SaveAsPdf_LineEndsBehindAnOptionalHyphenThatHasNoRoomToShow() {
        static string Run(int size, string content) => $"<w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"{size}\"/></w:rPr>{content}</w:r>";
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr><w:ind w:right=\"{9026 - 44 * 20}\"/></w:pPr>{Run(20, "<w:t xml:space=\"preserve\">xx </w:t>")}" +
            $"{Run(40, "<w:t>AA</w:t><w:softHyphen/>")}{Run(8, "<w:t>ii-rest</w:t>")}</w:p>", string.Format(TextFlowDefaults, string.Empty));
        double Baseline(string text) => pdf.GetPage(1).Letters.First(letter => letter.Value == text).StartBaseLine.Y;
        Assert.Equal(Baseline("x"), Baseline("A"), 1);
        Assert.Equal(Baseline("x"), Baseline("i"), 1);
        Assert.True(Baseline("r") < Baseline("i") - 1D);
    }
}
