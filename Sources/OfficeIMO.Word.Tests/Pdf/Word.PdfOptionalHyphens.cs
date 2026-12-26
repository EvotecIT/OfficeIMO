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
}
